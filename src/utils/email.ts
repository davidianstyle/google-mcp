import { gmail_v1 } from "googleapis";

/** Decodes a Gmail base64url string to raw bytes (safe for binary content like attachments). */
export function decodeBase64UrlToBuffer(data: string): Buffer {
  return Buffer.from(data.replace(/-/g, "+").replace(/_/g, "/"), "base64");
}

export function decodeBase64Url(data: string): string {
  return decodeBase64UrlToBuffer(data).toString("utf-8");
}

export function encodeBase64Url(data: string): string {
  return Buffer.from(data).toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

export function extractBody(payload: gmail_v1.Schema$MessagePart | undefined): { text: string; html: string } {
  if (!payload) return { text: "", html: "" };

  let text = "";
  let html = "";

  if (payload.mimeType === "text/plain" && payload.body?.data) {
    text = decodeBase64Url(payload.body.data);
  } else if (payload.mimeType === "text/html" && payload.body?.data) {
    html = decodeBase64Url(payload.body.data);
  }

  if (payload.parts) {
    for (const part of payload.parts) {
      if (part.mimeType === "text/plain" && part.body?.data) {
        text += decodeBase64Url(part.body.data);
      } else if (part.mimeType === "text/html" && part.body?.data) {
        html += decodeBase64Url(part.body.data);
      } else if (part.mimeType?.startsWith("multipart/") && part.parts) {
        const nested = extractBody(part);
        text += nested.text;
        html += nested.html;
      }
    }
  }

  return { text, html };
}

export function getHeader(headers: gmail_v1.Schema$MessagePartHeader[] | undefined, name: string): string {
  return headers?.find((h) => h.name?.toLowerCase() === name.toLowerCase())?.value || "";
}

/** Extracts the charset parameter from a Content-Type header value (e.g. 'text/plain; charset="iso-8859-1"'), if present. */
function extractCharset(contentType: string): string | undefined {
  const m = /charset\s*=\s*"?([^;"]+)"?/i.exec(contentType);
  return m ? m[1].trim() : undefined;
}

/**
 * Decodes a MIME part's base64url body data as text, honoring the part's own
 * Content-Type charset parameter (e.g. a non-UTF-8 sender like iso-8859-1)
 * via TextDecoder, then returns a normal JS string (UTF-8 internally, as all
 * JS strings are). Falls back to plain UTF-8 decoding when the part declares
 * no charset, declares utf-8, or names a charset TextDecoder doesn't
 * recognize.
 */
export function decodePartText(data: string, headers: gmail_v1.Schema$MessagePartHeader[] | undefined): string {
  const buf = decodeBase64UrlToBuffer(data);
  const charset = extractCharset(getHeader(headers, "content-type"));
  if (charset && !/^utf-?8$/i.test(charset)) {
    try {
      return new TextDecoder(charset).decode(buf);
    } catch {
      // Unrecognized/unsupported charset label -> fall back to UTF-8 below.
    }
  }
  return buf.toString("utf-8");
}

/** Strips CR/LF out of a header value so it can't inject additional header lines (or a body separator). */
function sanitizeHeaderValue(value: string): string {
  return value.replace(/[\r\n]+/g, " ").trim();
}

/**
 * RFC 2047-encodes a header value if it contains any non-ASCII characters
 * (e.g. "=?UTF-8?B?...?="), after stripping CR/LF. ASCII-only values are
 * returned unchanged (untouched, unencoded) so the common case stays
 * human-readable in the raw message.
 */
function encodeHeaderValue(value: string): string {
  const sanitized = sanitizeHeaderValue(value);
  // eslint-disable-next-line no-control-regex
  if (!/[^\x00-\x7F]/.test(sanitized)) return sanitized;
  return `=?UTF-8?B?${Buffer.from(sanitized, "utf-8").toString("base64")}?=`;
}

/** Free-text header (Subject etc.): CRLF-sanitized and RFC 2047-encoded when non-ASCII. */
function header(name: string, value: string): string {
  return `${name}: ${encodeHeaderValue(value)}`;
}

/**
 * Address header (To/Cc/Bcc/From): CRLF-sanitized only. RFC 2047
 * encoded-words are not allowed inside an addr-spec, so base64-encoding the
 * whole value would swallow the email address into an opaque blob and break
 * parsing/delivery. Non-ASCII display names pass through as raw UTF-8,
 * which Gmail accepts (SMTPUTF8) — imperfect for strict RFC 5322 relays,
 * but strictly better than corrupting the address.
 */
function addressHeader(name: string, value: string): string {
  return `${name}: ${sanitizeHeaderValue(value)}`;
}

/** Wraps a base64 string into CRLF-separated 76-character lines (RFC 2045 §6.8). */
function wrapBase64(base64: string): string {
  const lines: string[] = [];
  for (let i = 0; i < base64.length; i += 76) lines.push(base64.slice(i, i + 76));
  return lines.join("\r\n");
}

/**
 * Base64-encodes a MIME body part so arbitrarily long lines in the source
 * text (which would otherwise violate RFC 5322's 998-octet line limit)
 * become short, safe base64 lines instead.
 */
function escapeHtml(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/**
 * Converts a plain-text email body into simple HTML so Gmail never treats the
 * message as text-only. Gmail's compose editor re-saves text/plain-only drafts
 * with hard wraps at ~70 columns, and plain-text sends render as monospace
 * blocks in some clients; an HTML part keeps paragraphs flowing as written.
 *
 * Rules: blank lines separate blocks; a block whose lines all start with
 * "- " / "* " / "• " becomes <ul>; one whose lines all start with "1. " /
 * "1) " becomes <ol>; anything else becomes <p> with single newlines as <br>.
 */
export function textToHtml(text: string): string {
  const blocks = text.replace(/\r\n/g, "\n").trim().split(/\n{2,}/);
  const html = blocks.map((block) => {
    const lines = block.split("\n");
    const ul = /^\s*[-*•]\s+/;
    const ol = /^\s*\d+[.)]\s+/;
    if (lines.every((l) => ul.test(l))) {
      return `<ul>${lines.map((l) => `<li>${escapeHtml(l.replace(ul, ""))}</li>`).join("")}</ul>`;
    }
    if (lines.every((l) => ol.test(l))) {
      return `<ol>${lines.map((l) => `<li>${escapeHtml(l.replace(ol, ""))}</li>`).join("")}</ol>`;
    }
    return `<p>${lines.map(escapeHtml).join("<br>")}</p>`;
  });
  return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5">${html.join("")}</div>`;
}

function encodeBodyBase64(text: string): string {
  return wrapBase64(Buffer.from(text, "utf-8").toString("base64"));
}

/** An email attachment, already base64-encoded (standard base64, not URL-safe). */
export interface EmailAttachment {
  filename: string;
  mimeType: string;
  /** Standard base64 of the raw bytes. Whitespace is stripped before (re)wrapping to 76-char lines. */
  contentBase64: string;
}

/**
 * Renders just the MIME "body part" — a Content-Type/Content-Transfer-Encoding
 * header block plus the encoded body — without any message-level (To/From/…)
 * headers. Returned as a self-contained part so it can be used either at the
 * top level of a message or nested inside a multipart/mixed container (when
 * attachments are present).
 */
function renderBodyPart(opts: { body: string; htmlBody?: string; mimeType?: string }): string {
  // The Gmail tools default mimeType to multipart/alternative; when no htmlBody
  // is supplied, auto-generate one so Gmail never stores the message as
  // text-only (see textToHtml). An undefined/text-plain mimeType stays text-only.
  if (!opts.htmlBody && opts.mimeType === "multipart/alternative") {
    opts = { ...opts, htmlBody: textToHtml(opts.body) };
  }
  if (opts.htmlBody && opts.mimeType === "multipart/alternative") {
    const boundary = `alt_${Date.now()}`;
    const parts = [
      `--${boundary}\r\nContent-Type: text/plain; charset="UTF-8"\r\nContent-Transfer-Encoding: base64\r\n\r\n${encodeBodyBase64(opts.body)}`,
      `--${boundary}\r\nContent-Type: text/html; charset="UTF-8"\r\nContent-Transfer-Encoding: base64\r\n\r\n${encodeBodyBase64(opts.htmlBody)}`,
      `--${boundary}--`,
    ];
    return `Content-Type: multipart/alternative; boundary="${boundary}"\r\n\r\n` + parts.join("\r\n");
  }

  if (opts.htmlBody || opts.mimeType === "text/html") {
    return `Content-Type: text/html; charset="UTF-8"\r\nContent-Transfer-Encoding: base64\r\n\r\n${encodeBodyBase64(opts.htmlBody || opts.body)}`;
  }

  return `Content-Type: text/plain; charset="UTF-8"\r\nContent-Transfer-Encoding: base64\r\n\r\n${encodeBodyBase64(opts.body)}`;
}

/** Renders one attachment as a base64 MIME part with a Content-Disposition: attachment header. */
function renderAttachmentPart(att: EmailAttachment): string {
  // The filename lands in two structured header params; strip CR/LF (and any
  // stray quotes) so it can't break out of the quoted-string or inject headers.
  const filename = sanitizeHeaderValue(att.filename).replace(/"/g, "");
  const mimeType = sanitizeHeaderValue(att.mimeType) || "application/octet-stream";
  const body = wrapBase64(att.contentBase64.replace(/\s+/g, ""));
  return (
    `Content-Type: ${mimeType}; name="${filename}"\r\n` +
    `Content-Transfer-Encoding: base64\r\n` +
    `Content-Disposition: attachment; filename="${filename}"\r\n\r\n` +
    body
  );
}

/** An inline image part (e.g. a forwarded `<img src="cid:...">`): an attachment plus the Content-ID header that cid: references in the HTML body point at. */
export interface InlineImagePart extends EmailAttachment {
  /** RFC 2392 Content-ID header value. Normalized to include the angle brackets regardless of how it was supplied. */
  contentId: string;
}

/** Wraps a bare id in angle brackets if it doesn't already have them, since RFC 2392 Content-ID values are always delimited. */
function normalizeContentId(id: string): string {
  const trimmed = sanitizeHeaderValue(id);
  if (!trimmed) return trimmed;
  return trimmed.startsWith("<") ? trimmed : `<${trimmed}>`;
}

/** The MIME type of the "root" body part that a multipart/related wrapper would contain — text/html or multipart/alternative when there's an HTML body, text/plain otherwise. Used for RFC 2387's required `type` parameter. */
function rootPartMimeType(opts: { htmlBody?: string; mimeType?: string }): string {
  if (opts.htmlBody && opts.mimeType === "multipart/alternative") return "multipart/alternative";
  if (opts.htmlBody || opts.mimeType === "text/html") return "text/html";
  return "text/plain";
}

/** Renders one inline image as a base64 MIME part with Content-ID + Content-Disposition: inline, so cid: references in the HTML body resolve. */
function renderInlineImagePart(img: InlineImagePart): string {
  const filename = sanitizeHeaderValue(img.filename).replace(/"/g, "");
  const mimeType = sanitizeHeaderValue(img.mimeType) || "application/octet-stream";
  const contentId = normalizeContentId(img.contentId);
  const body = wrapBase64(img.contentBase64.replace(/\s+/g, ""));
  return (
    `Content-Type: ${mimeType}${filename ? `; name="${filename}"` : ""}\r\n` +
    `Content-Transfer-Encoding: base64\r\n` +
    `Content-ID: ${contentId}\r\n` +
    `Content-Disposition: inline${filename ? `; filename="${filename}"` : ""}\r\n\r\n` +
    body
  );
}

export function buildRawEmail(opts: {
  to: string[];
  subject: string;
  body: string;
  htmlBody?: string;
  cc?: string[];
  bcc?: string[];
  from?: string;
  inReplyTo?: string;
  references?: string;
  mimeType?: string;
  attachments?: EmailAttachment[];
  /** Inline (cid:) images referenced from htmlBody. Wraps the body part in multipart/related, Gmail's own shape for this. */
  inlineImages?: InlineImagePart[];
}): string {
  const headers: string[] = [];

  headers.push(addressHeader("To", opts.to.join(", ")));
  if (opts.from) headers.push(addressHeader("From", opts.from));
  if (opts.cc?.length) headers.push(addressHeader("Cc", opts.cc.join(", ")));
  if (opts.bcc?.length) headers.push(addressHeader("Bcc", opts.bcc.join(", ")));
  headers.push(header("Subject", opts.subject));
  if (opts.inReplyTo) {
    // Message-ID references are ASCII identifiers; sanitize only.
    headers.push(addressHeader("In-Reply-To", opts.inReplyTo));
    headers.push(addressHeader("References", opts.references || opts.inReplyTo));
  }
  headers.push(`MIME-Version: 1.0`);

  const bodyPart = renderBodyPart(opts);

  // Inline images wrap the body part in multipart/related so cid: references
  // in the HTML keep resolving. Skipped entirely when there are none, so the
  // no-inline-images path (every existing caller) is untouched.
  const contentPart = opts.inlineImages?.length
    ? (() => {
        const boundary = `related_${Date.now()}`;
        const parts = [bodyPart, ...opts.inlineImages!.map(renderInlineImagePart)];
        // RFC 2387 requires the `type` parameter on multipart/related, naming
        // the MIME type of the root (first) body part.
        const rootType = rootPartMimeType(opts);
        return (
          `Content-Type: multipart/related; boundary="${boundary}"; type="${rootType}"\r\n\r\n` +
          parts.map((p) => `--${boundary}\r\n${p}`).join("\r\n") +
          `\r\n--${boundary}--`
        );
      })()
    : bodyPart;

  // With attachments, wrap the content part + each attachment in multipart/mixed.
  // The "mixed_"/"alt_"/"related_" boundary prefixes contain "_" (not in the
  // base64 alphabet), so a boundary delimiter can never collide with encoded content.
  if (opts.attachments?.length) {
    const boundary = `mixed_${Date.now()}`;
    headers.push(`Content-Type: multipart/mixed; boundary="${boundary}"`);
    const parts = [contentPart, ...opts.attachments.map(renderAttachmentPart)];
    const body = parts.map((p) => `--${boundary}\r\n${p}`).join("\r\n") + `\r\n--${boundary}--`;
    return headers.join("\r\n") + "\r\n\r\n" + body;
  }

  // No attachments: the content part's Content-* headers sit at the message top level.
  return headers.join("\r\n") + "\r\n" + contentPart;
}

/** RFC 822 headers of the message being replied to (values as returned by Gmail's metadata format). */
export interface OriginalMessageHeaders {
  /** The original message's RFC 822 Message-ID header value, e.g. "<abc@mail.gmail.com>". */
  messageIdHeader: string;
  /** The original References header value (may be empty). */
  references: string;
  subject: string;
  from: string;
  to: string;
  cc: string;
}

export interface ReplyHeaders {
  to: string[];
  cc: string[];
  subject: string;
  inReplyTo: string;
  references: string;
}

/** Extracts the addr-spec from one address token ("Name <a@b.com>" -> "a@b.com"). */
export function extractEmailAddress(token: string): string {
  const angle = token.match(/<([^>]+)>/);
  return (angle ? angle[1] : token).trim();
}

/**
 * Splits an address-list header value into bare email addresses, respecting
 * commas that appear inside quoted display names or angle brackets.
 */
export function parseAddressList(headerValue: string): string[] {
  if (!headerValue) return [];
  const tokens: string[] = [];
  let current = "";
  let inQuote = false;
  let inAngle = false;
  for (const ch of headerValue) {
    if (ch === '"') inQuote = !inQuote;
    else if (ch === "<") inAngle = true;
    else if (ch === ">") inAngle = false;
    if (ch === "," && !inQuote && !inAngle) {
      tokens.push(current);
      current = "";
      continue;
    }
    current += ch;
  }
  tokens.push(current);
  return tokens.map(extractEmailAddress).filter((a) => a.length > 0);
}

/**
 * Builds RFC 5322-compliant reply headers from the original message's headers:
 * threads the reply via In-Reply-To + a References chain, prefixes the subject
 * with "Re:" (unless it already has one), and computes recipients. A plain
 * reply goes only to the original sender; reply-all additionally CCs the
 * original To + Cc recipients, minus the sender (already in To) and minus the
 * authenticated user (selfEmail).
 */
export function buildReplyHeaders(
  original: OriginalMessageHeaders,
  opts: { replyAll?: boolean; selfEmail?: string | string[] } = {}
): ReplyHeaders {
  const to = parseAddressList(original.from);
  const senderLower = new Set(to.map((a) => a.toLowerCase()));
  const selfLower = new Set(
    [opts.selfEmail ?? []].flat().map((a) => a.toLowerCase())
  );

  const cc: string[] = [];
  if (opts.replyAll) {
    const seen = new Set<string>();
    for (const addr of [...parseAddressList(original.to), ...parseAddressList(original.cc)]) {
      const lower = addr.toLowerCase();
      if (selfLower.has(lower)) continue; // don't reply to yourself
      if (senderLower.has(lower)) continue; // already in To
      if (seen.has(lower)) continue;
      seen.add(lower);
      cc.push(addr);
    }
  }

  const trimmedSubject = original.subject.trim();
  const subject = /^re:/i.test(trimmedSubject) ? trimmedSubject : `Re: ${trimmedSubject}`;

  const references = buildReferencesChain(original.references, original.messageIdHeader);

  return { to, cc, subject, inReplyTo: original.messageIdHeader, references };
}

/**
 * Extends a References chain with the message being threaded off of: appends
 * messageIdHeader to the original References header, or falls back to just
 * messageIdHeader when there was no prior chain (the first reply/forward in
 * a thread). Shared by buildReplyHeaders and gmail_forward_email so both
 * tools thread identically.
 */
export function buildReferencesChain(originalReferences: string, messageIdHeader: string): string {
  return originalReferences ? `${originalReferences.trim()} ${messageIdHeader}`.trim() : messageIdHeader;
}

export interface AttachmentInfo {
  attachmentId: string;
  filename: string;
  mimeType: string;
  size: number;
}

export function extractAttachments(payload: gmail_v1.Schema$MessagePart | undefined): AttachmentInfo[] {
  if (!payload) return [];
  const attachments: AttachmentInfo[] = [];

  function walk(part: gmail_v1.Schema$MessagePart) {
    if (part.filename && part.filename.length > 0 && part.body?.attachmentId) {
      attachments.push({
        attachmentId: part.body.attachmentId,
        filename: part.filename,
        mimeType: part.mimeType || "application/octet-stream",
        size: part.body.size || 0,
      });
    }
    if (part.parts) {
      for (const child of part.parts) {
        walk(child);
      }
    }
  }

  walk(payload);
  return attachments;
}

const NAMED_HTML_ENTITIES: Record<string, string> = {
  amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " ",
  copy: "©", reg: "®", trade: "™",
  mdash: "—", ndash: "–", hellip: "…",
  lsquo: "‘", rsquo: "’", ldquo: "“", rdquo: "”",
};

function decodeHtmlEntities(input: string): string {
  return input.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (match, entity: string) => {
    if (entity[0] === "#") {
      const isHex = entity[1] === "x" || entity[1] === "X";
      const codePoint = isHex ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10);
      if (Number.isNaN(codePoint)) return match;
      try {
        return String.fromCodePoint(codePoint);
      } catch {
        return match;
      }
    }
    return NAMED_HTML_ENTITIES[entity] ?? match;
  });
}

const DEFAULT_BODY_TEXT_MAX_LENGTH = 50_000;

/**
 * Caps `text` at `maxLength` characters, appending a truncation note when
 * anything was cut. Shared by the HTML-fallback path and plain-text bodies
 * so a huge email of either kind can't blow past response size limits.
 */
export function capTextLength(text: string, maxLength = DEFAULT_BODY_TEXT_MAX_LENGTH): string {
  if (text.length <= maxLength) return text;
  const shown = text.slice(0, maxLength);
  return `${shown}\n\n[truncated: showing ${maxLength} of ${text.length} characters]`;
}

/**
 * Basic HTML -> plain text conversion used as a fallback when a message has
 * no text/plain part: drops <script>/<style> blocks entirely, turns <br>
 * into newlines, strips all remaining tags, decodes common HTML entities,
 * and caps the result length (with a note) so a huge HTML email can't blow
 * past response size limits.
 */
export function htmlToText(html: string, maxLength = DEFAULT_BODY_TEXT_MAX_LENGTH): string {
  let text = html.replace(/<(script|style)[^>]*>[\s\S]*?<\/\1>/gi, "");
  text = text.replace(/<br\s*\/?>/gi, "\n");
  text = text.replace(/<[^>]+>/g, "");
  text = decodeHtmlEntities(text);
  text = text
    .replace(/[ \t]+/g, " ")
    .replace(/[ \t]*\n[ \t]*/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();

  return capTextLength(text, maxLength);
}

/**
 * Characters that carry no content but are not stripped by String#trim():
 * zero-width space/non-joiner/joiner, word joiner, combining grapheme joiner,
 * Mongolian vowel separator. Newsletter platforms pad with these.
 */
const BLANK_CHARS = /[\s\u200B-\u200D\u2060\u034F\u180E]/gu;

/**
 * Pick the best readable body for a message.
 *
 * Prefers text/plain, but only when it actually has content. An HTML-only
 * sender still emits a text/plain part, typically whitespace or zero-width
 * padding; that stub is truthy, so a bare truthiness test returns it and
 * discards the HTML alternative along with the whole message body.
 *
 * Both branches go through the same cap: htmlToText caps internally, and the
 * trimmed plain text is capped here.
 */
export function bestBodyText(
  body: { text: string; html: string },
  maxLength = DEFAULT_BODY_TEXT_MAX_LENGTH,
): string {
  const text = body.text.trim();
  if (text.replace(BLANK_CHARS, "") !== "") return capTextLength(text, maxLength);
  return body.html ? htmlToText(body.html, maxLength) : "";
}

export function formatMessage(msg: gmail_v1.Schema$Message): Record<string, unknown> {
  const headers = msg.payload?.headers;
  const body = extractBody(msg.payload);
  const attachments = extractAttachments(msg.payload);
  const rfc822MessageId = getHeader(headers, "message-id");
  return {
    id: msg.id,
    threadId: msg.threadId,
    // The RFC822 Message-ID header, grouped with the other identifiers. Unlike the Gmail
    // `id` above it is stable across mailboxes, so callers use it to cite a message
    // (`rfc822msgid:` searches) and to thread replies by hand. Omitted rather than returned
    // empty when absent, as some drafts have no Message-ID until they are sent.
    ...(rfc822MessageId ? { rfc822MessageId } : {}),
    labelIds: msg.labelIds,
    snippet: msg.snippet,
    subject: getHeader(headers, "subject"),
    from: getHeader(headers, "from"),
    to: getHeader(headers, "to"),
    cc: getHeader(headers, "cc"),
    date: getHeader(headers, "date"),
    body: bestBodyText(body),
    ...(attachments.length > 0 ? { attachments } : {}),
  };
}
