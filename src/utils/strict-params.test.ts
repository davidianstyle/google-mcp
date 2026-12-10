import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { z } from "zod";
import { OAuth2Client } from "google-auth-library";
import { InMemoryTransport, McpServer } from "@modelcontextprotocol/server";
import { createServer, type ToolFamily } from "../server.js";
import { assertToolsStrict, installToolErrorHandling } from "./errors.js";
import { deepStrict, newStrictifyStats } from "./strict-params.js";

function makeCtx() {
  return { auth: new OAuth2Client(), accountSlug: "test-slug" };
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
function schemaOf(server: McpServer, name: string): any {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  return (server as any)._registeredTools[name].inputSchema;
}

// The SDK's own `registerTool`, called on `server` without going through the
// patched choke point: how a registration that bypasses it looks.
// eslint-disable-next-line @typescript-eslint/no-explicit-any
function registerBypassingChokePoint(server: McpServer, ...args: any[]): void {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  (McpServer.prototype.registerTool as any).apply(server, args);
}

describe("strict tool parameters (registration choke point)", () => {
  // Independent of the shell: these tests assume the default (strict) mode.
  let server: McpServer;
  beforeAll(() => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", undefined);
    server = createServer(makeCtx());
  });
  afterAll(() => {
    vi.unstubAllEnvs();
  });
  const event = {
    calendarId: "primary",
    summary: "s",
    start: "2026-10-01T10:00:00",
    end: "2026-10-01T11:00:00",
  };

  it("makes every registered tool strict", () => {
    const { strict, passthrough, noArgs } = assertToolsStrict(server);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    expect(strict + passthrough + noArgs).toBe(
      Object.keys((server as any)._registeredTools).length
    );
    expect(strict).toBeGreaterThan(100);
    expect(passthrough).toBe(0);
  });

  it("rejects a misspelled top-level parameter", () => {
    const r = schemaOf(server, "calendar_create_event").safeParse({
      ...event,
      timezone: "UTC",
    });
    expect(r.success).toBe(false);
    expect(JSON.stringify(r.error.issues)).toContain("timezone");
  });

  it("rejects a misspelled nested parameter, including inside array items", () => {
    const s = schemaOf(server, "calendar_create_event");
    expect(s.safeParse({ ...event, reminders: { useDefault: false, override: [] } }).success).toBe(
      false
    );
    expect(s.safeParse({ ...event, attendees: [{ email: "a@b.c", optinal: true }] }).success).toBe(
      false
    );
  });

  it("accepts valid parameters unchanged, defaults still applied", () => {
    const r = schemaOf(server, "gmail_draft_email").safeParse({
      to: ["a@b.c"],
      subject: "s",
      body: "b",
    });
    expect(r.success).toBe(true);
    expect(r.data.mimeType).toBe("multipart/alternative");
  });

  it("accepts and ignores extra keys on a zero-parameter tool", () => {
    const schema = schemaOf(server, "gmail_list_labels");
    expect(schema.safeParse({}).success).toBe(true);
    const r = schema.safeParse({ random_string: "x" });
    expect(r.success).toBe(true);
    expect(r.data).toEqual({});
    expect(() => assertToolsStrict(server)).not.toThrow();
  });

  it("assertToolsStrict counts a zero-property object as a no-arg tool", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    registerBypassingChokePoint(s, "noargs-bypass", { inputSchema: {} }, async () => ({
      content: [],
    }));
    expect(() => assertToolsStrict(s)).not.toThrow();
  });

  it("assertToolsStrict accepts an explicit top-level passthrough as an opt-out", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    s.registerTool("loose", { inputSchema: { a: z.string() } }, async () => ({
      content: [],
    }));
    const before = assertToolsStrict(s);
    // simulate an explicit catchall schema registered by hand
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    (s as any)._registeredTools["loose"].inputSchema = z.looseObject({
      a: z.string(),
    });
    const after = assertToolsStrict(s);
    // counted as passthrough, not strict
    expect(after.passthrough).toBe(before.passthrough + 1);
    expect(after.strict).toBe(before.strict - 1);
  });

  it("assertToolsStrict names the missing private SDK internal", () => {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    expect(() => assertToolsStrict({} as any)).toThrow(/_registeredTools/);
  });

  it("registers a tool with a transformed parameter and still rejects unknown nested keys", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    s.registerTool(
      "pipe-ok",
      {
        inputSchema: {
          opts: z.object({ n: z.string() }).transform((o) => ({ n: o.n.toUpperCase() })),
        },
      },
      async () => ({ content: [] })
    );
    const schema = schemaOf(s, "pipe-ok");
    expect(schema.safeParse({ opts: { n: "a" } }).data).toEqual({
      opts: { n: "A" },
    });
    expect(schema.safeParse({ opts: { n: "a", extra: 1 } }).success).toBe(false);
    expect(() => assertToolsStrict(s)).not.toThrow();
  });

  it("leaves no loosely-registered tool behind when strictification throws", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    expect(() =>
      s.registerTool(
        "lazy-gap",
        { inputSchema: { o: z.lazy(() => z.object({ a: z.string() })) } },
        async () => ({ content: [] })
      )
    ).toThrow(/lazy-gap/);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    expect(Object.keys((s as any)._registeredTools)).not.toContain("lazy-gap");
    expect(() => assertToolsStrict(s)).not.toThrow();
  });

  it("fails the startup assertion when a tool bypasses the choke point", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    registerBypassingChokePoint(s, "bypass", { inputSchema: { a: z.string() } }, async () => ({
      content: [],
    }));
    expect(() => assertToolsStrict(s)).toThrow(/bypass/);
  });

  it("reaches objects inside a union and inside a record", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    s.registerTool(
      "union-record",
      {
        inputSchema: {
          u: z.union([z.object({ a: z.string() }), z.object({ b: z.string() })]).optional(),
          m: z.record(z.string(), z.object({ a: z.string() })).optional(),
        },
      },
      async () => ({ content: [] })
    );
    const schema = schemaOf(s, "union-record");
    expect(schema.safeParse({ u: { a: "x" }, m: { k: { a: "x" } } }).success).toBe(true);
    expect(schema.safeParse({ u: { a: "x", extra: 1 } }).success).toBe(false);
    expect(schema.safeParse({ m: { k: { a: "x", extra: 1 } } }).success).toBe(false);
  });

  it("refuses a recursive schema at registration and leaves no tool behind", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    const Node = z.object({
      name: z.string(),
      get children() {
        return z.array(Node).optional();
      },
    });
    let thrown: unknown;
    try {
      s.registerTool("recursive-gap", { inputSchema: { tree: Node.optional() } }, async () => ({
        content: [],
      }));
    } catch (error) {
      thrown = error;
    }
    expect(thrown).not.toBeInstanceOf(RangeError);
    expect(String(thrown)).toMatch(
      /recursive-gap has a recursive schema at tree\.children\.\[\]; recursive schemas are not supported/
    );
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    expect(Object.keys((s as any)._registeredTools)).not.toContain("recursive-gap");
    expect(() => assertToolsStrict(s)).not.toThrow();
  });

  it("refuses a recursive schema that builds a fresh node per access", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    const mk = (): z.ZodTypeAny =>
      z.object({
        name: z.string(),
        get kids() {
          return z.array(mk()).optional();
        },
      });
    let thrown: unknown;
    try {
      s.registerTool("fresh-recursion", { inputSchema: { tree: mk() } }, async () => ({
        content: [],
      }));
    } catch (error) {
      thrown = error;
    }
    expect(thrown).not.toBeInstanceOf(RangeError);
    expect(String(thrown)).toMatch(
      /fresh-recursion has a schema at tree\.kids\..* nests deeper than 64 nodes or recurses/
    );
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    expect(Object.keys((s as any)._registeredTools)).not.toContain("fresh-recursion");
  });

  it("throws at registration when an object is nested under z.preprocess", () => {
    const s = createServer(makeCtx(), { families: ["meet"] });
    expect(() =>
      s.registerTool(
        "preprocess-gap",
        {
          inputSchema: {
            opts: z.preprocess((v) => v, z.object({ timeZone: z.string().optional() })),
          },
        },
        async () => ({ content: [] })
      )
    ).toThrow(/preprocess-gap/);
  });
});

describe("schema reuse", () => {
  it("accepts one object schema reused in siblings, an array and a union, each use strict", () => {
    // A bare server with the real choke point, so no other tool's schema is involved.
    const s = new McpServer({ name: "t", version: "0" });
    installToolErrorHandling(s);
    const Pt = z.object({ x: z.number() });
    s.registerTool(
      "reuse",
      {
        inputSchema: {
          a: Pt.optional(),
          b: Pt.optional(),
          list: z.array(Pt).optional(),
          either: z.union([Pt, z.string()]).optional(),
        },
      },
      async () => ({ content: [] })
    );
    const schema = schemaOf(s, "reuse");
    expect(
      schema.safeParse({
        a: { x: 1 },
        b: { x: 2 },
        list: [{ x: 3 }],
        either: { x: 4 },
      }).success
    ).toBe(true);
    expect(schema.safeParse({ a: { x: 1, y: 0 } }).success).toBe(false);
    expect(schema.safeParse({ b: { x: 1, y: 0 } }).success).toBe(false);
    expect(schema.safeParse({ list: [{ x: 1, y: 0 }] }).success).toBe(false);
    expect(schema.safeParse({ either: { x: 1, y: 0 } }).success).toBe(false);
  });
});

describe("deepStrict", () => {
  it("preserves descriptions, checks, and function defaults on rebuilt wrappers", () => {
    let n = 0;
    const src = z
      .array(z.object({ a: z.string() }))
      .min(1)
      .default(() => [{ a: `v${++n}` }])
      .describe("the list");
    const out = deepStrict(src, newStrictifyStats());
    expect(out.description).toBe("the list");
    expect(out.safeParse([]).success).toBe(false); // .min(1) survived
    expect(out.parse(undefined)).toEqual([{ a: "v1" }]);
    expect(out.parse(undefined)).toEqual([{ a: "v2" }]); // default still re-evaluated
    expect(out.safeParse([{ a: "x", b: 1 }]).success).toBe(false);
  });

  it("leaves explicit passthrough objects alone", () => {
    const stats = newStrictifyStats();
    const out = deepStrict(z.looseObject({ a: z.string() }), stats);
    expect(out.safeParse({ a: "x", extra: 1 }).success).toBe(true);
    expect(stats.explicitCatchall).toBe(1);
  });
});

describe("deepStrict edge cases", () => {
  it("keeps walking below an object that is already .strict()", () => {
    const out = deepStrict(
      z.object({ o: z.strictObject({ n: z.object({ x: z.string() }) }) }),
      newStrictifyStats()
    );
    expect(out.safeParse({ o: { n: { x: "a" } } }).success).toBe(true);
    expect(out.safeParse({ o: { n: { x: "a", typo: 1 } } }).success).toBe(false);
  });
  it("keeps an object's own error map for issues other than unrecognized keys", () => {
    const own = z.object(
      { a: z.string() },
      {
        error: (iss) => (iss.code === "invalid_type" ? "o must be an object" : undefined),
      }
    );
    const out = deepStrict(z.object({ o: own }), newStrictifyStats());
    const r = out.safeParse({ o: "not-an-object" });
    expect(r.success).toBe(false);
    expect(r.error.issues[0].message).toBe("o must be an object");
    expect(out.safeParse({ o: { a: "x", b: 1 } }).error.issues[0].message).toContain(
      "Valid keys: a"
    );
  });
  it("refuses .catch() rather than turning a typo into a silent fallback", () => {
    expect(() =>
      deepStrict(
        z.object({ o: z.object({ a: z.string() }).catch({ a: "DEFAULT" }) }),
        newStrictifyStats()
      )
    ).toThrow(/catch/);
  });
});

/** Just enough of an MCP client to initialize a session and call tools. */
async function rawClient(transport: InMemoryTransport) {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const pending = new Map<number, (message: any) => void>();
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  transport.onmessage = (message: any) => pending.get(message.id)?.(message);
  await transport.start();
  let nextId = 0;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const request = (method: string, params: unknown) =>
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    new Promise<any>((resolve, reject) => {
      const id = ++nextId;
      pending.set(id, (m) =>
        m.error ? reject(new Error(JSON.stringify(m.error))) : resolve(m.result)
      );
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      void transport.send({ jsonrpc: "2.0", id, method, params } as any);
    });
  await request("initialize", {
    protocolVersion: "2025-06-18",
    capabilities: {},
    clientInfo: { name: "test", version: "0" },
  });
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  await transport.send({
    jsonrpc: "2.0",
    method: "notifications/initialized",
  } as any);
  return {
    callTool: (params: { name: string; arguments: Record<string, unknown> }) =>
      request("tools/call", params),
  };
}

describe("GOOGLE_MCP_STRICT_PARAMS runtime opt-out", () => {
  const open: Array<{ close(): Promise<void> }> = [];
  afterEach(async () => {
    for (const c of open.splice(0)) await c.close();
    vi.unstubAllEnvs();
    vi.restoreAllMocks();
  });

  // Builds the server exactly as startup does (env read inside createServer),
  // registers an argument-echoing tool through the same patched
  // `server.registerTool` every service uses, and connects it to a minimal
  // JSON-RPC client over the SDK's in-memory transport, so calls go through
  // the SDK's real `tools/call` validation.
  async function connect(families: ToolFamily[] = ["calendar"]) {
    const s = createServer(makeCtx(), { families });
    s.registerTool(
      "echo_args",
      { inputSchema: { timeZone: z.string().optional() } },
      async (args) => ({
        content: [{ type: "text", text: JSON.stringify(args) }],
      })
    );
    s.registerTool(
      "nested_args",
      {
        inputSchema: {
          range: z.object({ start: z.string(), end: z.string() }).optional(),
          none: z.object({}).optional(),
          blanket: z.object({ a: z.string() }, "must be an object").optional(),
          authored: z
            .strictObject(
              { a: z.string() },
              {
                error: (i) =>
                  i.code === "unrecognized_keys" ? "only 'a' is allowed here" : undefined,
              }
            )
            .optional(),
        },
      },
      async (args) => ({
        content: [{ type: "text", text: JSON.stringify(args) }],
      })
    );
    const [clientSide, serverSide] = InMemoryTransport.createLinkedPair();
    await s.connect(serverSide);
    open.push(clientSide, s);
    return rawClient(clientSide);
  }
  const stray = { timeZone: "UTC", tmiezone: "UTC" };
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const text = (r: any) => r.content[0].text as string;

  it("unset: a stray key is rejected with an input validation error", async () => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", undefined);
    const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});
    const client = await connect();
    for (const name of ["echo_args", "calendar_get_current_time"]) {
      const r = await client.callTool({ name, arguments: stray });
      expect(r.isError).toBe(true);
      expect(text(r)).toMatch(
        new RegExp(`^Input validation error: Invalid arguments for tool ${name}: `)
      );
      expect(text(r)).toContain("tmiezone");
    }
    expect(errSpy).not.toHaveBeenCalledWith(expect.stringContaining("GOOGLE_MCP_STRICT_PARAMS"));
  });

  for (const value of ["1", "false", ""]) {
    it(`=${JSON.stringify(value)}: strict stays on through the request path`, async () => {
      vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", value);
      const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});
      const client = await connect();
      const r = await client.callTool({
        name: "calendar_get_current_time",
        arguments: stray,
      });
      expect(r.isError).toBe(true);
      expect(text(r)).toContain('Unrecognized key: "tmiezone"');
      const lines = errSpy.mock.calls.filter((c) =>
        String(c[0]).includes("GOOGLE_MCP_STRICT_PARAMS")
      );
      if (value === "") {
        expect(lines).toHaveLength(0);
      } else {
        expect(lines).toHaveLength(1);
        expect(String(lines[0][0])).toContain("not recognized");
      }
    });
  }

  it("unset: Slides outline and text-box parameters reject misspelled keys", async () => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", undefined);
    const client = await connect(["slides"]);
    const outline = await client.callTool({
      name: "slides_create_presentation",
      arguments: { title: "t", slides: [{ title: "a", note: "speaker" }] },
    });
    expect(outline.isError).toBe(true);
    expect(text(outline)).toContain(
      'slides.0: Unrecognized key: "note". Valid keys: layout, title, subtitle, body, notes'
    );
    const textBox = await client.callTool({
      name: "slides_add_text",
      arguments: { presentationId: "p", slideObjectId: "s", text: "x", fontsize: 12 },
    });
    expect(textBox.isError).toBe(true);
    expect(text(textBox)).toContain('Unrecognized key: "fontsize"');
    expect(text(textBox)).toContain("fontSize");
  });

  it("unset: the rejection names the valid keys at the level of the stray key", async () => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", undefined);
    const client = await connect();
    const top = await client.callTool({
      name: "calendar_get_current_time",
      arguments: stray,
    });
    expect(text(top)).toMatch(
      /^Input validation error: Invalid arguments for tool calendar_get_current_time: /
    );
    expect(text(top)).toContain('Unrecognized key: "tmiezone". Valid keys: timeZone');
    const two = await client.callTool({
      name: "calendar_get_current_time",
      arguments: { tz: "UTC", zone: "UTC" },
    });
    expect(text(two)).toContain('Unrecognized keys: "tz", "zone". Valid keys: timeZone');
    const nested = await client.callTool({
      name: "nested_args",
      arguments: { range: { start: "a", end: "b", ennd: "c" } },
    });
    expect(nested.isError).toBe(true);
    expect(text(nested)).toContain('range: Unrecognized key: "ennd". Valid keys: start, end');
    const empty = await client.callTool({
      name: "nested_args",
      arguments: { none: { x: 1 } },
    });
    expect(text(empty)).toContain('none: Unrecognized key: "x". Valid keys: (none)');
  });

  it("unset: a schema's own unrecognized-key message wins over the valid-keys hint", async () => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", undefined);
    const client = await connect();
    const authored = await client.callTool({
      name: "nested_args",
      arguments: { authored: { a: "x", b: 1 } },
    });
    expect(authored.isError).toBe(true);
    expect(text(authored)).toContain("authored: only 'a' is allowed here");
    expect(text(authored)).not.toContain("Valid keys");
    const plain = await client.callTool({
      name: "nested_args",
      arguments: { range: { start: "a", end: "b", x: 1 } },
    });
    expect(text(plain)).toContain('range: Unrecognized key: "x". Valid keys: start, end');
  });

  it("unset: a blanket object message does not replace the valid-keys hint", async () => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", undefined);
    const client = await connect();
    const stray = await client.callTool({
      name: "nested_args",
      arguments: { blanket: { a: "x", b: 1 } },
    });
    expect(stray.isError).toBe(true);
    expect(text(stray)).toContain('blanket: Unrecognized key: "b". Valid keys: a');
    const wrongType = await client.callTool({
      name: "nested_args",
      arguments: { blanket: "not-an-object" },
    });
    expect(wrongType.isError).toBe(true);
    expect(text(wrongType)).toContain("blanket: must be an object");
  });

  it("=0: the same call succeeds and the stray key is dropped; one stderr line names the variable", async () => {
    vi.stubEnv("GOOGLE_MCP_STRICT_PARAMS", "0");
    const errSpy = vi.spyOn(console, "error").mockImplementation(() => {});
    const client = await connect();
    const echoed = await client.callTool({
      name: "echo_args",
      arguments: stray,
    });
    expect(echoed.isError).toBeFalsy();
    expect(JSON.parse(text(echoed))).toEqual({ timeZone: "UTC" });
    const now = await client.callTool({
      name: "calendar_get_current_time",
      arguments: stray,
    });
    expect(now.isError).toBeFalsy();
    expect(JSON.parse(text(now)).timeZone).toBe("UTC");
    const nested = await client.callTool({
      name: "nested_args",
      arguments: { range: { start: "a", end: "b", ennd: "c" } },
    });
    expect(nested.isError).toBeFalsy();
    expect(JSON.parse(text(nested))).toEqual({
      range: { start: "a", end: "b" },
    });
    const lines = errSpy.mock.calls.filter((c) =>
      String(c[0]).includes("GOOGLE_MCP_STRICT_PARAMS")
    );
    expect(lines).toHaveLength(1);
  });
});
