import { McpServer } from "@modelcontextprotocol/server";
import { google, gmail_v1 } from "googleapis";
import { z } from "zod";
import { writeFile, readFile } from "node:fs/promises";
import { basename, extname } from "node:path";
import { ServiceContext } from "../../types.js";
import { textResult } from "../../utils/formatting.js";
import {
  buildRawEmail,
  buildReferencesChain,
  buildReplyHeaders,
  decodeBase64UrlToBuffer,
  encodeBase64Url,
  extractAttachments,
  extractEmailAddress,
  bestBodyText,
  extractBody,
  formatMessage,
  getHeader,
  htmlToText,
  type EmailAttachment,
  type InlineImagePart,
  type OriginalMessageHeaders,
} from "../../utils/email.js";
import {
  buildForwardRawEmail,
  checkForwardRawSize,
  estimateForwardSize,
  largestAttachments,
  parseForwardContent,
  selectForwardAttachments,
  type ForwardAttachment,
  type ForwardHeaderFields,
} from "../../utils/forward.js";
import { withConcurrencyLimit } from "../../utils/concurrency.js";
import {
  mapGoogleError,
  isInsufficientScopeError,
  describeMissingScopeError,
} from "../../utils/errors.js";
import {
  ensureCacheInitialized,
  maybePeriodicSweep,
  cachePath,
} from "../../utils/download-cache.js";

const FILTER_TEMPLATES: Record<
  string,
  { criteria: Record<string, unknown>; action: Record<string, unknown> }
> = {
  newsletter: { criteria: { query: "unsubscribe" }, action: { removeLabelIds: ["INBOX"] } },
  social_notifications: {
    criteria: { from: "notification" },
    action: { removeLabelIds: ["INBOX"] },
  },
  auto_archive_noreply: { criteria: { from: "noreply" }, action: { removeLabelIds: ["INBOX"] } },
};

// Hard cap for inline (base64-in-response) attachment downloads, mirroring
// drive_download_file's inline-mode cap: keeps tool responses from blowing
// past MCP/LLM context budgets. Larger attachments are written to disk.
const MAX_INLINE_ATTACHMENT_BYTES = 2 * 1024 * 1024;

// Minimal extension -> MIME map used to guess an attachment's content type when
// the caller doesn't supply one. Falls back to application/octet-stream.
const EXT_TO_MIME: Record<string, string> = {
  ".txt": "text/plain",
  ".md": "text/markdown",
  ".csv": "text/csv",
  ".html": "text/html",
  ".json": "application/json",
  ".pdf": "application/pdf",
  ".zip": "application/zip",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".doc": "application/msword",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};

// Gmail's "metadata" format returns ONLY the headers named in metadataHeaders, so a header
// missing from these lists comes back absent rather than erroring — a silent false negative.
// Both lists are exported so a test can pin the entries that callers depend on.
export const SEARCH_METADATA_HEADERS = ["From", "To", "Subject", "Date", "Message-ID"];
export const THREAD_METADATA_HEADERS = ["From", "To", "Cc", "Date", "Subject", "Message-ID"];

export type SearchHit = {
  id?: string | null;
  threadId?: string | null;
  snippet?: string | null;
  subject?: string;
  from?: string;
  date?: string;
  rfc822MessageId?: string;
};

export function projectSearchHit(msg: gmail_v1.Schema$Message): SearchHit {
  const headers = msg.payload?.headers;
  const rfc822MessageId = getHeader(headers, "message-id");
  return {
    id: msg.id,
    threadId: msg.threadId,
    snippet: msg.snippet,
    subject: getHeader(headers, "subject"),
    from: getHeader(headers, "from"),
    date: getHeader(headers, "date"),
    ...(rfc822MessageId ? { rfc822MessageId } : {}),
  };
}

// Per-message body snippet cap for thread reads: a whole thread can be many
// long messages, so each is trimmed to keep the aggregate response bounded.
const THREAD_BODY_MAX = 2000;
export function pruneThreadMessage(msg: gmail_v1.Schema$Message): Record<string, unknown> {
  const headers = msg.payload?.headers;
  const rfc822MessageId = getHeader(headers, "message-id");
  const body = extractBody(msg.payload);
  let text = bestBodyText(body);
  if (text.length > THREAD_BODY_MAX) text = `${text.slice(0, THREAD_BODY_MAX)}\n\n[truncated]`;
  return {
    id: msg.id,
    from: getHeader(headers, "from"),
    to: getHeader(headers, "to"),
    cc: getHeader(headers, "cc"),
    date: getHeader(headers, "date"),
    subject: getHeader(headers, "subject"),
    // Present only when Message-ID was requested — see THREAD_METADATA_HEADERS.
    ...(rfc822MessageId ? { rfc822MessageId } : {}),
    body: text,
  };
}

const attachmentSchema = z.object({
  path: z.string().optional().describe("Local filesystem path to read the attachment from"),
  content_base64: z
    .string()
    .optional()
    .describe("Base64 of the file bytes, as an alternative to path"),
  filename: z.string().optional().describe("Attachment filename; defaults to the basename of path"),
  mime_type: z
    .string()
    .optional()
    .describe("MIME type; guessed from the file extension if omitted"),
});
type AttachmentInput = z.infer<typeof attachmentSchema>;

/** Resolves attachment inputs (path or base64) into ready-to-encode EmailAttachments. */
async function resolveAttachments(
  attachments: AttachmentInput[] | undefined
): Promise<EmailAttachment[]> {
  if (!attachments?.length) return [];
  return Promise.all(
    attachments.map(async (att) => {
      let contentBase64: string;
      let filename = att.filename;
      if (att.path) {
        const buf = await readFile(att.path); // throws a clean ENOENT if missing
        contentBase64 = buf.toString("base64");
        filename ||= basename(att.path);
      } else if (att.content_base64) {
        contentBase64 = att.content_base64;
      } else {
        throw new Error("Each attachment must supply either a path or content_base64.");
      }
      if (!filename) throw new Error("Attachment from content_base64 requires a filename.");
      const mimeType =
        att.mime_type || EXT_TO_MIME[extname(filename).toLowerCase()] || "application/octet-stream";
      return { filename, mimeType, contentBase64 };
    })
  );
}

/**
 * Resolves one forward leaf's bytes: already-inline body.data wins (no
 * network call needed); otherwise fetches it via attachments.get. Shared by
 * gmail_forward_email's attachment and inline-image resolution below.
 */
async function resolveForwardBytes(
  api: gmail_v1.Gmail,
  messageId: string,
  item: ForwardAttachment
): Promise<string> {
  if (item.contentBase64) return item.contentBase64;
  if (!item.attachmentId) return "";
  const res = await api.users.messages.attachments.get({
    userId: "me",
    messageId,
    id: item.attachmentId,
  });
  return decodeBase64UrlToBuffer(res.data.data || "").toString("base64");
}

/**
 * Resolves both the inline-image and regular-attachment byte sets for a
 * forward in one pass, fetching at most 5 attachments concurrently (the same
 * limit used elsewhere in this file) rather than the uncapped parallelism of
 * Promise.all. A rejection from any single fetch fails the whole forward —
 * the original Promise.all-based resolvers had the same fail-fast behavior,
 * and a forward missing one of its attachments isn't a forward worth sending
 * silently.
 */
async function resolveForwardLeaves(
  api: gmail_v1.Gmail,
  messageId: string,
  inlineItems: ForwardAttachment[],
  attachmentItems: ForwardAttachment[]
): Promise<{ inlineImages: InlineImagePart[]; attachments: EmailAttachment[] }> {
  const combined = [...inlineItems, ...attachmentItems];
  const settled = await withConcurrencyLimit(combined, 5, (item) =>
    resolveForwardBytes(api, messageId, item)
  );
  const failure = settled.find((r): r is PromiseRejectedResult => r.status === "rejected");
  if (failure) throw failure.reason;
  const bytes = (settled as PromiseFulfilledResult<string>[]).map((r) => r.value);

  const inlineImages = inlineItems.map((item, i) => ({
    filename: item.filename,
    mimeType: item.mimeType,
    contentBase64: bytes[i],
    contentId: item.contentId || "",
  }));
  const attachments = attachmentItems.map((item, i) => ({
    filename: item.filename,
    mimeType: item.mimeType,
    contentBase64: bytes[inlineItems.length + i],
  }));
  return { inlineImages, attachments };
}

/**
 * Picks which sendAs entry gmail_get_signature should return: an exact
 * sendAsEmail match when one is given, otherwise the account's default
 * send-as address, falling back to the first entry if none is marked
 * default (Gmail always has at least the primary address, but defensively
 * handle an empty/odd list rather than throwing).
 */
export function pickSendAs(
  sendAsList: gmail_v1.Schema$SendAs[],
  sendAsEmail?: string
): gmail_v1.Schema$SendAs | undefined {
  if (sendAsEmail) return sendAsList.find((s) => s.sendAsEmail === sendAsEmail);
  return sendAsList.find((s) => s.isDefault) ?? sendAsList[0];
}

/**
 * Resolves a caller-supplied `from` (a bare address or "Name <addr>") against the
 * account's verified send-as aliases (from users.settings.sendAs.list), returning
 * the exact From header value to use. The match is by address only — any display
 * name the caller supplied is ignored in favor of the verified alias's own
 * displayName (Gmail's source of truth for how that alias should show up), falling
 * back to the bare address when the alias has no displayName set. Throws a clear
 * error naming the valid aliases when the address isn't one of them, so a typo or a
 * stale/unverified address fails loudly instead of silently sending as the default.
 */
export function resolveFromAddress(from: string, sendAsList: gmail_v1.Schema$SendAs[]): string {
  const addr = extractEmailAddress(from).toLowerCase();
  // Gmail leaves a "pending" alias unverified and silently rewrites From to the
  // default address, so treat it as unusable. The primary address carries no
  // verificationStatus and stays valid.
  const isPending = (s: gmail_v1.Schema$SendAs) => s.verificationStatus === "pending";
  const match = sendAsList.find((s) => s.sendAsEmail?.toLowerCase() === addr);
  if (match && isPending(match)) {
    const valid = sendAsList
      .filter((s) => !isPending(s))
      .map((s) => s.sendAsEmail)
      .filter(Boolean)
      .join(", ");
    throw new Error(
      `"${from}" is a send-as alias that is still pending verification, so Gmail would silently send from the default address instead. Valid aliases: ${valid || "(none configured)"}.`
    );
  }
  if (!match) {
    const valid = sendAsList
      .filter((s) => !isPending(s))
      .map((s) => s.sendAsEmail)
      .filter(Boolean)
      .join(", ");
    throw new Error(
      `"${from}" is not a verified send-as address on this account. Valid aliases: ${valid || "(none configured)"}.`
    );
  }
  return match.displayName
    ? `${formatDisplayName(match.displayName)} <${match.sendAsEmail}>`
    : match.sendAsEmail!;
}

/**
 * Renders a display name for an address header. Names containing RFC 5322
 * specials (or whitespace-only edge cases) must be a quoted-string, otherwise
 * e.g. "Doe, Jane <a@b.c>" parses as two mailboxes. `"` and `\` are
 * backslash-escaped. Non-ASCII passes through as raw UTF-8, matching how
 * buildRawEmail's address headers treat it.
 */
export function formatDisplayName(name: string): string {
  const clean = name.replace(/[\r\n]+/g, " ").trim();
  if (!/[()<>[\]:;@\\,."]/.test(clean)) return clean;
  return `"${clean.replace(/[\\"]/g, "\\$&")}"`;
}

const GMAIL_SETTINGS_SCOPE = "https://www.googleapis.com/auth/gmail.settings.basic";

export function registerGmailTools(server: McpServer, ctx: ServiceContext): void {
  const api = google.gmail({ version: "v1", auth: ctx.auth });

  // Cache the authenticated user's email address (users.getProfile) for the
  // process lifetime. Only used as a reply-all self-exclusion fallback, and it
  // can't change mid-process, so one lookup covers every reply.
  let cachedProfileEmail: string | undefined;
  let profileFetched = false;
  async function getSelfEmail(): Promise<string | undefined> {
    if (profileFetched) return cachedProfileEmail;
    try {
      const res = await api.users.getProfile({ userId: "me" });
      cachedProfileEmail = res.data.emailAddress || undefined;
    } catch {
      cachedProfileEmail = undefined;
    }
    profileFetched = true;
    return cachedProfileEmail;
  }

  server.registerTool(
    "gmail_search_emails",
    {
      description:
        "Search emails using Gmail search syntax. Each hit includes `rfc822MessageId` (the RFC822 Message-ID header, angle brackets included) alongside the Gmail `id`, so a result can be cited or re-found across mailboxes without a second fetch.",
      inputSchema: z.object({
        query: z.string().describe("Gmail search query (e.g., 'from:example@gmail.com')"),
        maxResults: z.number().optional().describe("Maximum number of results to return"),
        pageToken: z
          .string()
          .optional()
          .describe("Token from a previous call's nextPageToken to fetch the next page"),
      }),
    },
    async ({ query, maxResults, pageToken }) => {
      const gmail = api;
      const res = await gmail.users.messages.list({
        userId: "me",
        q: query,
        maxResults: maxResults || 10,
        pageToken,
      });
      if (!res.data.messages?.length) return textResult("No messages found.");

      const ids = res.data.messages;
      const settled = await withConcurrencyLimit(ids, 5, async (m) => {
        const full = await gmail.users.messages.get({
          userId: "me",
          id: m.id!,
          format: "metadata",
          metadataHeaders: SEARCH_METADATA_HEADERS,
        });
        return projectSearchHit(full.data);
      });

      const messages: SearchHit[] = [];
      const failures: Array<{ id?: string | null; error: string }> = [];
      settled.forEach((result, i) => {
        if (result.status === "fulfilled") {
          messages.push(result.value);
        } else {
          failures.push({ id: ids[i].id, error: mapGoogleError(result.reason) });
        }
      });

      return textResult({
        messages,
        nextPageToken: res.data.nextPageToken,
        ...(failures.length ? { failures } : {}),
      });
    }
  );

  server.registerTool(
    "gmail_read_email",
    {
      description:
        "Read the full content of an email. Returns headers, body and attachment metadata, plus `rfc822MessageId` — the RFC822 Message-ID header, returned verbatim with its angle brackets. Unlike the Gmail `id`, it is stable across mailboxes, so it is what `rfc822msgid:` searches and hand-built In-Reply-To threading need.",
      inputSchema: z.object({
        messageId: z.string().describe("ID of the email message to retrieve"),
      }),
    },
    async ({ messageId }) => {
      const res = await api.users.messages.get({ userId: "me", id: messageId, format: "full" });
      return textResult(formatMessage(res.data));
    }
  );

  server.registerTool(
    "gmail_send_email",
    {
      description:
        "Send a brand-new email. To reply within an existing thread (correct threading headers, Re: subject), use gmail_reply_to_email instead.",
      inputSchema: z.object({
        to: z.array(z.string()).describe("Recipient email addresses"),
        subject: z.string().describe("Email subject"),
        body: z
          .string()
          .describe(
            'Email body (plain text). IMPORTANT: do NOT hard-wrap lines — write each paragraph as one long line; separate paragraphs with a blank line. Lines starting with "- " become bullets and "1. " become numbered items. An HTML part is generated automatically so Gmail keeps paragraphs flowing; only pass htmlBody if you need custom markup.'
          ),
        htmlBody: z.string().optional().describe("HTML version of the email body"),
        cc: z.array(z.string()).optional().describe("CC recipients"),
        bcc: z.array(z.string()).optional().describe("BCC recipients"),
        from: z
          .string()
          .optional()
          .describe(
            "Send-as address to send from (bare address or \"Name <addr>\"), instead of the account's default address. Must be one of the account's verified send-as aliases (Gmail Settings > Accounts > Send mail as); an unverified address is rejected with the list of valid aliases."
          ),
        mimeType: z
          .enum(["text/plain", "text/html", "multipart/alternative"])
          .optional()
          .default("multipart/alternative")
          .describe(
            "Defaults to multipart/alternative (plain text + auto-generated HTML). text/plain forces a text-only message, which Gmail hard-wraps at ~70 columns when the draft is opened."
          ),
        threadId: z.string().optional().describe("Thread ID to reply to"),
        inReplyTo: z
          .string()
          .optional()
          .describe(
            "RFC822 Message-ID header value to reference (not a Gmail message id). Prefer gmail_reply_to_email, which fills this in for you."
          ),
        attachments: z
          .array(attachmentSchema)
          .optional()
          .describe("Files to attach, each { path | content_base64, filename?, mime_type? }"),
      }),
    },
    async (opts) => {
      const attachments = await resolveAttachments(opts.attachments);
      const from = await resolveFromParam(opts.from);
      const raw = encodeBase64Url(buildRawEmail({ ...opts, from, attachments }));
      const res = await api.users.messages.send({
        userId: "me",
        requestBody: { raw, threadId: opts.threadId },
      });
      return textResult({
        id: res.data.id,
        threadId: res.data.threadId,
        labelIds: res.data.labelIds,
      });
    }
  );

  // Fetches the account's verified send-as aliases, translating the
  // insufficient-scope case into the same actionable error gmail_get_signature uses.
  async function listSendAs(): Promise<gmail_v1.Schema$SendAs[]> {
    try {
      const res = await api.users.settings.sendAs.list({ userId: "me" });
      return res.data.sendAs || [];
    } catch (error) {
      if (isInsufficientScopeError(error)) {
        throw new Error(
          describeMissingScopeError(GMAIL_SETTINGS_SCOPE, { accountSlug: ctx.accountSlug })
        );
      }
      throw error;
    }
  }

  // Resolves an optional `from` tool param against the account's verified send-as
  // aliases into the exact From header value, or undefined when `from` is omitted
  // (in which case the message sends/drafts as the account's default address,
  // unchanged from prior behavior).
  async function resolveFromParam(from: string | undefined): Promise<string | undefined> {
    if (!from) return undefined;
    const sendAsList = await listSendAs();
    return resolveFromAddress(from, sendAsList);
  }

  server.registerTool(
    "gmail_draft_email",
    {
      description: "Create an email draft",
      inputSchema: z.object({
        to: z.array(z.string()).describe("Recipient email addresses"),
        subject: z.string().describe("Email subject"),
        body: z
          .string()
          .describe(
            'Email body (plain text). IMPORTANT: do NOT hard-wrap lines — write each paragraph as one long line; separate paragraphs with a blank line. Lines starting with "- " become bullets and "1. " become numbered items. An HTML part is generated automatically so Gmail keeps paragraphs flowing; only pass htmlBody if you need custom markup.'
          ),
        htmlBody: z.string().optional().describe("HTML version of the email body"),
        cc: z.array(z.string()).optional().describe("CC recipients"),
        bcc: z.array(z.string()).optional().describe("BCC recipients"),
        from: z
          .string()
          .optional()
          .describe(
            "Send-as address to draft from (bare address or \"Name <addr>\"), instead of the account's default address. Must be one of the account's verified send-as aliases (Gmail Settings > Accounts > Send mail as); an unverified address is rejected with the list of valid aliases."
          ),
        mimeType: z
          .enum(["text/plain", "text/html", "multipart/alternative"])
          .optional()
          .default("multipart/alternative")
          .describe(
            "Defaults to multipart/alternative (plain text + auto-generated HTML). text/plain forces a text-only message, which Gmail hard-wraps at ~70 columns when the draft is opened."
          ),
        threadId: z.string().optional().describe("Thread ID to reply to"),
        inReplyTo: z
          .string()
          .optional()
          .describe("RFC822 Message-ID header value being replied to (not a Gmail message id)"),
        attachments: z
          .array(attachmentSchema)
          .optional()
          .describe("Files to attach, each { path | content_base64, filename?, mime_type? }"),
      }),
    },
    async (opts) => {
      const attachments = await resolveAttachments(opts.attachments);
      const from = await resolveFromParam(opts.from);
      const raw = encodeBase64Url(buildRawEmail({ ...opts, from, attachments }));
      const res = await api.users.drafts.create({
        userId: "me",
        requestBody: { message: { raw, threadId: opts.threadId } },
      });
      return textResult({
        draftId: res.data.id,
        messageId: res.data.message?.id,
        threadId: res.data.message?.threadId,
      });
    }
  );

  server.registerTool(
    "gmail_reply_to_email",
    {
      description:
        "Reply to an existing email, correctly threaded. Pass the Gmail API message id of the message you're replying to; this fetches its RFC822 Message-ID/References/Subject and builds a proper In-Reply-To + References chain, a 'Re:' subject, and reuses the thread. Use this instead of gmail_send_email whenever you're responding to a received message.",
      inputSchema: z.object({
        messageId: z
          .string()
          .describe("Gmail API id of the message being replied to (e.g. from gmail_search_emails)"),
        body: z
          .string()
          .describe(
            'Reply body (plain text). IMPORTANT: do NOT hard-wrap lines — write each paragraph as one long line; separate paragraphs with a blank line. Lines starting with "- " become bullets and "1. " become numbered items. An HTML part is generated automatically so Gmail keeps paragraphs flowing; only pass htmlBody if you need custom markup.'
          ),
        htmlBody: z.string().optional().describe("HTML version of the reply body"),
        from: z
          .string()
          .optional()
          .describe(
            "Send-as address to reply from (bare address or \"Name <addr>\"), instead of the account's default address. Must be one of the account's verified send-as aliases (Gmail Settings > Accounts > Send mail as); an unverified address is rejected with the list of valid aliases."
          ),
        mimeType: z
          .enum(["text/plain", "text/html", "multipart/alternative"])
          .optional()
          .default("multipart/alternative")
          .describe(
            "Defaults to multipart/alternative (plain text + auto-generated HTML). text/plain forces a text-only message, which Gmail hard-wraps at ~70 columns when the draft is opened."
          ),
        replyAll: z
          .boolean()
          .optional()
          .default(false)
          .describe(
            "Reply to the sender plus all other recipients (To+Cc), excluding yourself. Default false replies only to the sender."
          ),
        cc: z
          .array(z.string())
          .optional()
          .describe("Extra CC recipients to add on top of those computed for the reply"),
        bcc: z.array(z.string()).optional().describe("BCC recipients"),
        attachments: z
          .array(attachmentSchema)
          .optional()
          .describe("Files to attach, each { path | content_base64, filename?, mime_type? }"),
      }),
    },
    async (opts) => {
      const original = await api.users.messages.get({
        userId: "me",
        id: opts.messageId,
        format: "metadata",
        metadataHeaders: ["Message-ID", "References", "Subject", "From", "To", "Cc"],
      });
      const headers = original.data.payload?.headers;
      const originalHeaders: OriginalMessageHeaders = {
        messageIdHeader: getHeader(headers, "message-id"),
        references: getHeader(headers, "references"),
        subject: getHeader(headers, "subject"),
        from: getHeader(headers, "from"),
        to: getHeader(headers, "to"),
        cc: getHeader(headers, "cc"),
      };
      const from = await resolveFromParam(opts.from);
      // Exclude both the primary address and the alias we're replying from, so a
      // reply-all sent as an alias doesn't CC that alias.
      const selfEmail = opts.replyAll
        ? [
            await getSelfEmail(),
            from ? (from.match(/<([^<>]+)>\s*$/)?.[1] ?? from) : undefined,
          ].filter((a): a is string => !!a)
        : undefined;
      const reply = buildReplyHeaders(originalHeaders, { replyAll: opts.replyAll, selfEmail });
      const cc = [...reply.cc, ...(opts.cc || [])];
      const attachments = await resolveAttachments(opts.attachments);

      const raw = encodeBase64Url(
        buildRawEmail({
          to: reply.to,
          cc: cc.length ? cc : undefined,
          bcc: opts.bcc,
          subject: reply.subject,
          body: opts.body,
          htmlBody: opts.htmlBody,
          from,
          mimeType: opts.mimeType,
          inReplyTo: reply.inReplyTo || undefined,
          references: reply.references || undefined,
          attachments,
        })
      );
      const res = await api.users.messages.send({
        userId: "me",
        requestBody: { raw, threadId: original.data.threadId || undefined },
      });
      return textResult({
        id: res.data.id,
        threadId: res.data.threadId,
        to: reply.to,
        cc,
        subject: reply.subject,
      });
    }
  );

  server.registerTool(
    "gmail_forward_email",
    {
      description:
        "Forward an existing email, mirroring Gmail's web Forward button: preserves the original text/plain and text/html bodies, inline (cid:) images, and attachments, and keeps the forward in the original message's thread. Use this instead of reading the body yourself and re-sending it.",
      inputSchema: z.object({
        messageId: z
          .string()
          .describe("Gmail API id of the message to forward (e.g. from gmail_search_emails)"),
        to: z.array(z.string()).describe("Recipient email addresses"),
        cc: z.array(z.string()).optional().describe("CC recipients"),
        bcc: z.array(z.string()).optional().describe("BCC recipients"),
        note: z
          .string()
          .optional()
          .describe(
            "Plain-text note to add above the forwarded message, your own words introducing it"
          ),
        includeAttachments: z
          .boolean()
          .optional()
          .default(true)
          .describe(
            "Carry the original's regular attachments along. Inline (cid:) images are always kept regardless — they're part of the rendered body, not an optional extra."
          ),
        includeSignature: z
          .boolean()
          .optional()
          .default(true)
          .describe(
            "Insert the default send-as signature (see gmail_get_signature) after the note and before the forwarded-message block, as Gmail's web UI does."
          ),
        asDraft: z
          .boolean()
          .optional()
          .default(false)
          .describe(
            "Create a draft instead of sending immediately, so the forward can be reviewed first."
          ),
      }),
    },
    async ({ messageId, to, cc, bcc, note, includeAttachments, includeSignature, asDraft }) => {
      const original = await api.users.messages.get({
        userId: "me",
        id: messageId,
        format: "full",
      });
      const headers = original.data.payload?.headers;

      const originalHeaderFields: ForwardHeaderFields = {
        from: getHeader(headers, "from"),
        date: getHeader(headers, "date"),
        subject: getHeader(headers, "subject"),
        to: getHeader(headers, "to"),
        cc: getHeader(headers, "cc") || undefined,
      };
      const messageIdHeader = getHeader(headers, "message-id");
      const references = getHeader(headers, "references");

      const parsed = parseForwardContent(original.data.payload);
      const selected = selectForwardAttachments(parsed, includeAttachments);

      // Cheap pre-download size estimate from Gmail's already-known body.size
      // on each selected part, before fetching a single attachment byte — a
      // forward that's already way over the limit shouldn't cost a multi-MB
      // download just to be refused afterward.
      const selectedParts = [...selected.inlineImages, ...selected.attachments];
      const bodyBytes =
        Buffer.byteLength(parsed.text, "utf-8") + Buffer.byteLength(parsed.html, "utf-8");
      const estimate = estimateForwardSize(selectedParts, bodyBytes);
      if (!estimate.ok) {
        return textResult({
          error: `Forward is too large to send: an estimated ${estimate.estimatedBytes} bytes, over Gmail's ${estimate.limitBytes}-byte send limit, before even fetching attachment bytes.`,
          estimatedBytes: estimate.estimatedBytes,
          limitBytes: estimate.limitBytes,
          largestAttachments: largestAttachments(
            selectedParts.map((a) => ({ filename: a.filename, size: a.size }))
          ),
          suggestion:
            "Retry with includeAttachments:false to drop regular attachments (inline images are always kept, since they're part of the body).",
        });
      }

      // Only fetch bytes for what we're actually keeping — a dropped attachment
      // (includeAttachments:false) never costs a network round trip.
      const { inlineImages, attachments } = await resolveForwardLeaves(
        api,
        messageId,
        selected.inlineImages,
        selected.attachments
      );

      let signature: { text: string; html: string } | undefined;
      let signatureWarning: string | undefined;
      if (includeSignature) {
        try {
          const sendAsRes = await api.users.settings.sendAs.list({ userId: "me" });
          const target = pickSendAs(sendAsRes.data.sendAs || []);
          // Uncapped: a signature is never long enough to need the 50k display
          // cap, but htmlToText's truncation note has no business ending up
          // inside an outgoing message if it somehow were.
          if (target?.signature)
            signature = { html: target.signature, text: htmlToText(target.signature, Infinity) };
        } catch (err) {
          // The signature is a nice-to-have on a forward, not a requirement —
          // a lookup failure shouldn't block it, but the caller is told it was skipped.
          signatureWarning = `Signature omitted: lookup failed (${err instanceof Error ? err.message : String(err)}).`;
        }
      }

      const raw = buildForwardRawEmail({
        to,
        cc,
        bcc,
        originalSubject: originalHeaderFields.subject,
        originalHeaderFields,
        note,
        signature,
        originalBody: { text: parsed.text, html: parsed.html },
        inlineImages,
        attachments,
        inReplyTo: messageIdHeader || undefined,
        references: messageIdHeader ? buildReferencesChain(references, messageIdHeader) : undefined,
      });

      const sizeCheck = checkForwardRawSize(raw);
      if (!sizeCheck.ok) {
        const biggest = largestAttachments(
          selectedParts.map((a) => ({ filename: a.filename, size: a.size }))
        );
        return textResult({
          error: `Forward is too large to send: the MIME message is ${sizeCheck.totalBytes} bytes, over Gmail's ${sizeCheck.limitBytes}-byte send limit.`,
          totalBytes: sizeCheck.totalBytes,
          limitBytes: sizeCheck.limitBytes,
          largestAttachments: biggest,
          suggestion:
            "Retry with includeAttachments:false to drop regular attachments (inline images are always kept, since they're part of the body).",
        });
      }

      const warnings = [signatureWarning, ...parsed.warnings].filter((w): w is string => !!w);
      const encodedRaw = encodeBase64Url(raw);
      const threadId = original.data.threadId || undefined;
      if (asDraft) {
        const res = await api.users.drafts.create({
          userId: "me",
          requestBody: { message: { raw: encodedRaw, threadId } },
        });
        return textResult({
          draftId: res.data.id,
          messageId: res.data.message?.id,
          threadId: res.data.message?.threadId,
          ...(warnings.length && { warning: warnings.join(" ") }),
        });
      }
      const res = await api.users.messages.send({
        userId: "me",
        requestBody: { raw: encodedRaw, threadId },
      });
      return textResult({
        id: res.data.id,
        threadId: res.data.threadId,
        ...(warnings.length && { warning: warnings.join(" ") }),
      });
    }
  );

  server.registerTool(
    "gmail_modify_email",
    {
      description: "Modify email labels (add/remove)",
      inputSchema: z.object({
        messageId: z.string().describe("ID of the message to modify"),
        addLabelIds: z.array(z.string()).optional().describe("Label IDs to add"),
        removeLabelIds: z.array(z.string()).optional().describe("Label IDs to remove"),
      }),
    },
    async ({ messageId, addLabelIds, removeLabelIds }) => {
      const res = await api.users.messages.modify({
        userId: "me",
        id: messageId,
        requestBody: { addLabelIds: addLabelIds || [], removeLabelIds: removeLabelIds || [] },
      });
      return textResult({ id: res.data.id, labelIds: res.data.labelIds });
    }
  );

  server.registerTool(
    "gmail_delete_email",
    {
      description: "Move an email to trash",
      inputSchema: z.object({
        messageId: z.string().describe("ID of the message to trash"),
      }),
    },
    async ({ messageId }) => {
      await api.users.messages.trash({ userId: "me", id: messageId });
      return textResult({ success: true, messageId });
    }
  );

  server.registerTool(
    "gmail_batch_delete_emails",
    {
      description: "Permanently delete multiple emails",
      inputSchema: z.object({
        messageIds: z.array(z.string()).describe("IDs of messages to delete"),
      }),
    },
    async ({ messageIds }) => {
      await api.users.messages.batchDelete({ userId: "me", requestBody: { ids: messageIds } });
      return textResult({ success: true, count: messageIds.length });
    }
  );

  server.registerTool(
    "gmail_batch_modify_emails",
    {
      description: "Modify labels on multiple emails",
      inputSchema: z.object({
        messageIds: z.array(z.string()).describe("IDs of messages to modify"),
        addLabelIds: z.array(z.string()).optional().describe("Label IDs to add"),
        removeLabelIds: z.array(z.string()).optional().describe("Label IDs to remove"),
      }),
    },
    async ({ messageIds, addLabelIds, removeLabelIds }) => {
      await api.users.messages.batchModify({
        userId: "me",
        requestBody: {
          ids: messageIds,
          addLabelIds: addLabelIds || [],
          removeLabelIds: removeLabelIds || [],
        },
      });
      return textResult({ success: true, count: messageIds.length });
    }
  );

  server.registerTool(
    "gmail_create_filter",
    {
      description: "Create a Gmail filter with custom criteria and actions",
      inputSchema: z.object({
        criteria: z
          .object({
            from: z.string().optional(),
            to: z.string().optional(),
            subject: z.string().optional(),
            query: z.string().optional(),
            negatedQuery: z.string().optional(),
            hasAttachment: z.boolean().optional(),
            excludeChats: z.boolean().optional(),
            size: z.number().optional(),
            sizeComparison: z.enum(["unspecified", "smaller", "larger"]).optional(),
          })
          .describe("Filter matching criteria"),
        action: z
          .object({
            addLabelIds: z.array(z.string()).optional(),
            removeLabelIds: z.array(z.string()).optional(),
            forward: z.string().optional(),
          })
          .describe("Actions to perform on matching emails"),
      }),
    },
    async ({ criteria, action }) => {
      const res = await api.users.settings.filters.create({
        userId: "me",
        requestBody: { criteria, action },
      });
      return textResult({ id: res.data.id, criteria: res.data.criteria, action: res.data.action });
    }
  );

  server.registerTool(
    "gmail_create_filter_from_template",
    {
      description: "Create a filter from a predefined template",
      inputSchema: z.object({
        template: z
          .enum(["newsletter", "social_notifications", "auto_archive_noreply"])
          .describe("Template name"),
        customizations: z
          .object({
            from: z.string().optional(),
            to: z.string().optional(),
            subject: z.string().optional(),
            query: z.string().optional(),
            addLabelIds: z.array(z.string()).optional(),
            removeLabelIds: z.array(z.string()).optional(),
            forward: z.string().optional(),
          })
          .optional()
          .describe("Customizations to apply on top of the template"),
      }),
    },
    async ({ template, customizations }) => {
      const tpl = FILTER_TEMPLATES[template];
      // Split customizations into criteria-shaped keys vs action-shaped keys
      // explicitly, rather than spreading the whole object into criteria —
      // addLabelIds/removeLabelIds/forward are FilterAction fields, not
      // FilterCriteria fields, and don't belong there.
      const criteria: Record<string, unknown> = { ...tpl.criteria };
      if (customizations?.from !== undefined) criteria.from = customizations.from;
      if (customizations?.to !== undefined) criteria.to = customizations.to;
      if (customizations?.subject !== undefined) criteria.subject = customizations.subject;
      if (customizations?.query !== undefined) criteria.query = customizations.query;

      const action: Record<string, unknown> = { ...tpl.action };
      if (customizations?.addLabelIds) action.addLabelIds = customizations.addLabelIds;
      if (customizations?.removeLabelIds) action.removeLabelIds = customizations.removeLabelIds;
      if (customizations?.forward) action.forward = customizations.forward;

      const res = await api.users.settings.filters.create({
        userId: "me",
        requestBody: { criteria, action },
      });
      return textResult({
        id: res.data.id,
        template,
        criteria: res.data.criteria,
        action: res.data.action,
      });
    }
  );

  server.registerTool(
    "gmail_delete_filter",
    {
      description: "Delete a Gmail filter",
      inputSchema: z.object({
        filterId: z.string().describe("ID of the filter to delete"),
      }),
    },
    async ({ filterId }) => {
      await api.users.settings.filters.delete({ userId: "me", id: filterId });
      return textResult({ success: true, filterId });
    }
  );

  server.registerTool(
    "gmail_get_filter",
    {
      description: "Get details of a Gmail filter",
      inputSchema: z.object({
        filterId: z.string().describe("ID of the filter to retrieve"),
      }),
    },
    async ({ filterId }) => {
      const res = await api.users.settings.filters.get({ userId: "me", id: filterId });
      return textResult(res.data);
    }
  );

  server.registerTool(
    "gmail_list_filters",
    { description: "List all Gmail filters", inputSchema: z.object({}) },
    async () => {
      const res = await api.users.settings.filters.list({ userId: "me" });
      return textResult(res.data.filter || []);
    }
  );

  server.registerTool(
    "gmail_create_label",
    {
      description: "Create a Gmail label",
      inputSchema: z.object({
        name: z.string().describe("Label name"),
        messageListVisibility: z.enum(["show", "hide"]).optional(),
        labelListVisibility: z.enum(["labelShow", "labelShowIfUnread", "labelHide"]).optional(),
      }),
    },
    async ({ name, messageListVisibility, labelListVisibility }) => {
      const res = await api.users.labels.create({
        userId: "me",
        requestBody: { name, messageListVisibility, labelListVisibility },
      });
      return textResult({ id: res.data.id, name: res.data.name });
    }
  );

  server.registerTool(
    "gmail_delete_label",
    {
      description: "Delete a Gmail label",
      inputSchema: z.object({
        labelId: z.string().describe("ID of the label to delete"),
      }),
    },
    async ({ labelId }) => {
      await api.users.labels.delete({ userId: "me", id: labelId });
      return textResult({ success: true, labelId });
    }
  );

  server.registerTool(
    "gmail_update_label",
    {
      description: "Update a Gmail label",
      inputSchema: z.object({
        labelId: z.string().describe("ID of the label to update"),
        name: z.string().optional().describe("New label name"),
        messageListVisibility: z.enum(["show", "hide"]).optional(),
        labelListVisibility: z.enum(["labelShow", "labelShowIfUnread", "labelHide"]).optional(),
      }),
    },
    async ({ labelId, name, messageListVisibility, labelListVisibility }) => {
      const res = await api.users.labels.update({
        userId: "me",
        id: labelId,
        requestBody: { name, messageListVisibility, labelListVisibility },
      });
      return textResult({ id: res.data.id, name: res.data.name });
    }
  );

  server.registerTool(
    "gmail_list_labels",
    { description: "List all Gmail labels", inputSchema: z.object({}) },
    async () => {
      const res = await api.users.labels.list({ userId: "me" });
      return textResult(
        res.data.labels?.map((l) => ({ id: l.id, name: l.name, type: l.type })) || []
      );
    }
  );

  server.registerTool(
    "gmail_get_or_create_label",
    {
      description: "Get a label by name, creating it if it doesn't exist",
      inputSchema: z.object({
        name: z.string().describe("Label name"),
      }),
    },
    async ({ name }) => {
      const gmail = api;
      const labels = await gmail.users.labels.list({ userId: "me" });
      const existing = labels.data.labels?.find(
        (l) => l.name?.toLowerCase() === name.toLowerCase()
      );
      if (existing) return textResult({ id: existing.id, name: existing.name, created: false });

      const res = await gmail.users.labels.create({ userId: "me", requestBody: { name } });
      return textResult({ id: res.data.id, name: res.data.name, created: true });
    }
  );

  server.registerTool(
    "gmail_list_attachments",
    {
      description: "List attachments on an email (returns attachment IDs, filenames, sizes)",
      inputSchema: z.object({
        messageId: z.string().describe("ID of the email message"),
      }),
    },
    async ({ messageId }) => {
      const res = await api.users.messages.get({ userId: "me", id: messageId, format: "full" });
      const attachments = extractAttachments(res.data.payload);
      return textResult(attachments.length > 0 ? attachments : "No attachments found.");
    }
  );

  server.registerTool(
    "gmail_download_attachment",
    {
      description: `Download an email attachment. Returns inline base64 for attachments up to ~${MAX_INLINE_ATTACHMENT_BYTES} bytes; larger attachments (or when outputPath is given) are written to disk instead and a path is returned.`,
      inputSchema: z.object({
        messageId: z.string().describe("ID of the message containing the attachment"),
        attachmentId: z.string().describe("ID of the attachment to download"),
        outputPath: z
          .string()
          .optional()
          .describe(
            "Local path to write the attachment to. If omitted, small attachments are returned inline as base64 and large attachments are written to a temp path instead."
          ),
      }),
    },
    async ({ messageId, attachmentId, outputPath }) => {
      const res = await api.users.messages.attachments.get({
        userId: "me",
        messageId,
        id: attachmentId,
      });
      const data = res.data.data;
      if (!data) return textResult({ error: "Attachment has no data" });

      const buffer = decodeBase64UrlToBuffer(data);
      const sizeBytes = res.data.size ?? buffer.byteLength;

      if (!outputPath && sizeBytes <= MAX_INLINE_ATTACHMENT_BYTES) {
        return textResult({ data, size: sizeBytes, encoding: "base64url" });
      }

      let path = outputPath;
      if (!path) {
        await ensureCacheInitialized();
        maybePeriodicSweep();
        path = cachePath(`attachment-${attachmentId}`, "bin");
      }
      await writeFile(path, buffer);
      return textResult({ path, size: buffer.byteLength });
    }
  );

  server.registerTool(
    "gmail_read_thread",
    {
      description:
        "Read an entire email thread (conversation) at once — every message's headers and a trimmed body — given a thread id, each with its `rfc822MessageId`. Use this instead of gmail_read_email when you need the full back-and-forth context of a conversation.",
      inputSchema: z.object({
        threadId: z
          .string()
          .describe("Gmail thread id (the threadId field on any message in the thread)"),
        format: z
          .enum(["full", "metadata"])
          .optional()
          .default("full")
          .describe("full includes trimmed message bodies; metadata returns headers only"),
      }),
    },
    async ({ threadId, format }) => {
      const res = await api.users.threads.get({
        userId: "me",
        id: threadId,
        format,
        ...(format === "metadata" ? { metadataHeaders: THREAD_METADATA_HEADERS } : {}),
      });
      return textResult({
        threadId: res.data.id,
        messageCount: res.data.messages?.length || 0,
        messages: res.data.messages?.map(pruneThreadMessage) || [],
      });
    }
  );

  server.registerTool(
    "gmail_get_profile",
    {
      description:
        "Get the authenticated user's Gmail profile: their email address plus total message/thread counts.",
      inputSchema: z.object({}),
    },
    async () => {
      const res = await api.users.getProfile({ userId: "me" });
      return textResult({
        emailAddress: res.data.emailAddress,
        messagesTotal: res.data.messagesTotal,
        threadsTotal: res.data.threadsTotal,
        historyId: res.data.historyId,
      });
    }
  );

  server.registerTool(
    "gmail_list_drafts",
    {
      description:
        "List saved email drafts (draft id + a summary of each). Send one with gmail_send_draft or discard it with gmail_delete_draft.",
      inputSchema: z.object({
        maxResults: z.number().optional().describe("Maximum number of drafts to return"),
        pageToken: z
          .string()
          .optional()
          .describe("Token from a previous call's nextPageToken to fetch the next page"),
      }),
    },
    async ({ maxResults, pageToken }) => {
      const res = await api.users.drafts.list({
        userId: "me",
        maxResults: maxResults || 20,
        pageToken,
      });
      if (!res.data.drafts?.length)
        return textResult({ drafts: [], nextPageToken: res.data.nextPageToken });

      const settled = await withConcurrencyLimit(res.data.drafts, 5, async (d) => {
        const full = await api.users.drafts.get({ userId: "me", id: d.id!, format: "metadata" });
        const headers = full.data.message?.payload?.headers;
        return {
          draftId: full.data.id,
          messageId: full.data.message?.id,
          threadId: full.data.message?.threadId,
          to: getHeader(headers, "to"),
          subject: getHeader(headers, "subject"),
          snippet: full.data.message?.snippet,
        };
      });
      const drafts = settled
        .filter((r) => r.status === "fulfilled")
        .map((r) => (r as PromiseFulfilledResult<unknown>).value);
      return textResult({ drafts, nextPageToken: res.data.nextPageToken });
    }
  );

  server.registerTool(
    "gmail_send_draft",
    {
      description: "Send an existing draft by its draft id.",
      inputSchema: z.object({
        draftId: z.string().describe("Id of the draft to send (from gmail_list_drafts)"),
      }),
    },
    async ({ draftId }) => {
      const res = await api.users.drafts.send({ userId: "me", requestBody: { id: draftId } });
      return textResult({
        id: res.data.id,
        threadId: res.data.threadId,
        labelIds: res.data.labelIds,
      });
    }
  );

  server.registerTool(
    "gmail_delete_draft",
    {
      description: "Permanently delete a draft by its draft id (discards it without sending).",
      inputSchema: z.object({
        draftId: z.string().describe("Id of the draft to delete"),
      }),
    },
    async ({ draftId }) => {
      await api.users.drafts.delete({ userId: "me", id: draftId });
      return textResult({ success: true, draftId });
    }
  );

  server.registerTool(
    "gmail_get_vacation",
    {
      description: "Get the current vacation responder (out-of-office auto-reply) settings.",
      inputSchema: z.object({}),
    },
    async () => {
      const res = await api.users.settings.getVacation({ userId: "me" });
      return textResult(res.data);
    }
  );

  server.registerTool(
    "gmail_set_vacation",
    {
      description:
        "Enable or disable the vacation responder (out-of-office auto-reply). Set enableAutoReply=false to turn it off.",
      inputSchema: z.object({
        enableAutoReply: z.boolean().describe("Whether the auto-reply is active"),
        responseSubject: z.string().optional().describe("Subject line of the auto-reply"),
        responseBodyPlainText: z.string().optional().describe("Plain-text auto-reply body"),
        responseBodyHtml: z.string().optional().describe("HTML auto-reply body"),
        restrictToContacts: z
          .boolean()
          .optional()
          .describe("Only auto-reply to people in your contacts"),
        restrictToDomain: z
          .boolean()
          .optional()
          .describe("Only auto-reply to people in your organization's domain"),
        startTime: z
          .string()
          .optional()
          .describe("Start time as epoch milliseconds (string). Omit to start immediately."),
        endTime: z
          .string()
          .optional()
          .describe("End time as epoch milliseconds (string). Omit for no end."),
      }),
    },
    async (opts) => {
      const res = await api.users.settings.updateVacation({
        userId: "me",
        requestBody: {
          enableAutoReply: opts.enableAutoReply,
          responseSubject: opts.responseSubject,
          responseBodyPlainText: opts.responseBodyPlainText,
          responseBodyHtml: opts.responseBodyHtml,
          restrictToContacts: opts.restrictToContacts,
          restrictToDomain: opts.restrictToDomain,
          startTime: opts.startTime,
          endTime: opts.endTime,
        },
      });
      return textResult(res.data);
    }
  );

  server.registerTool(
    "gmail_get_signature",
    {
      description:
        "Get the real Gmail signature configured in Gmail's UI (Settings > General > Signature), as verbatim HTML — not reconstructed or guessed. Use this before drafting/sending mail that should carry the user's signature, since gmail_draft_email/gmail_send_email do not inject it automatically (the Gmail API only sends the MIME it's given; the signature is normally added client-side by the Gmail web/app UI). Returns the default send-as address's signature unless sendAsEmail is given. Works with the existing gmail.modify grant — no additional OAuth scope is required (verified live against a token carrying no gmail.settings.basic). Google's reference docs list gmail.settings.basic for this endpoint and it enforces more loosely than that; if enforcement ever tightens, the tool returns a message naming the missing scope and the re-auth step, and retrying will not help.",
      inputSchema: z.object({
        sendAsEmail: z
          .string()
          .optional()
          .describe(
            "Specific send-as address to read the signature for, instead of the account's default send-as address"
          ),
      }),
    },
    async ({ sendAsEmail }) => {
      const sendAsList = await listSendAs();
      const target = pickSendAs(sendAsList, sendAsEmail);
      if (!target) {
        return textResult({
          error: sendAsEmail
            ? `No send-as address found matching ${sendAsEmail}.`
            : "No send-as addresses configured on this account.",
        });
      }

      return textResult({
        sendAsEmail: target.sendAsEmail,
        displayName: target.displayName,
        isDefault: target.isDefault ?? false,
        signature: target.signature ?? "",
      });
    }
  );
}
