import "dotenv/config";
import pdfParse from "pdf-parse";

const DEFAULT_SCOPE = "https://graph.microsoft.com/.default";
const DEFAULT_AUTHORITY_HOST = "https://login.microsoftonline.com";
const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
const MAX_CHUNK_BYTES = 4 * 1024 * 1024;

// ---------------------------------------------------------------------------
// Env helpers
// ---------------------------------------------------------------------------

function requireEnv(name) {
  const value = process.env[name];
  if (!value) {
    throw new Error(`Missing required environment variable: ${name}`);
  }
  return value;
}

function trimSlashes(value) {
  return value.replace(/\/+$/, "");
}

// ---------------------------------------------------------------------------
// Recipient allowlist
// Reads MS_ALLOWED_TO_ADDRESSES and MS_ALLOWED_TO_DOMAINS from env once.
// ---------------------------------------------------------------------------

function loadAllowlist() {
  const rawAddresses = process.env.MS_ALLOWED_TO_ADDRESSES || "";
  const rawDomains = process.env.MS_ALLOWED_TO_DOMAINS || "";

  const addresses = rawAddresses
    .split(",")
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);

  const domains = rawDomains
    .split(",")
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);

  return { addresses, domains };
}

const ALLOWLIST = loadAllowlist();

/**
 * Returns true if the given email address is permitted by the allowlist.
 * Both MS_ALLOWED_TO_ADDRESSES and MS_ALLOWED_TO_DOMAINS are checked.
 * If both lists are empty the address is rejected (fail-closed).
 */
function isAddressAllowed(address) {
  if (!address) return false;
  const lower = address.trim().toLowerCase();

  if (ALLOWLIST.addresses.includes(lower)) return true;

  const atIdx = lower.indexOf("@");
  if (atIdx !== -1) {
    const domain = lower.slice(atIdx + 1);
    if (ALLOWLIST.domains.some((d) => domain === d || domain.endsWith("." + d))) {
      return true;
    }
  }

  return false;
}

/**
 * Collects all recipient addresses from a message payload (to/cc/bcc) and
 * throws a descriptive error if any address is not on the allowlist.
 * Only called for outbound operations (send, draft, reply).
 */
function assertRecipientsAllowed(payload) {
  if (ALLOWLIST.addresses.length === 0 && ALLOWLIST.domains.length === 0) {
    throw new Error(
      "Outbound mail is disabled: set MS_ALLOWED_TO_ADDRESSES or MS_ALLOWED_TO_DOMAINS in your .env to enable sending."
    );
  }

  const fields = [
    { key: "toRecipients", label: "to" },
    { key: "ccRecipients", label: "cc" },
    { key: "bccRecipients", label: "bcc" },
    { key: "replyTo", label: "reply_to" },
  ];

  const blocked = [];

  for (const { key, label } of fields) {
    for (const recipient of payload[key] || []) {
      const address = recipient?.emailAddress?.address;
      if (address && !isAddressAllowed(address)) {
        blocked.push(`${label}:${address}`);
      }
    }
  }

  if (blocked.length > 0) {
    throw new Error(
      `Recipient(s) not in allowlist: ${blocked.join(", ")}. ` +
        "Update MS_ALLOWED_TO_ADDRESSES or MS_ALLOWED_TO_DOMAINS to permit them."
    );
  }
}

function hasRecipientFields(payload) {
  return [
    "toRecipients",
    "ccRecipients",
    "bccRecipients",
    "replyTo",
  ].some((key) => key in payload);
}

// ---------------------------------------------------------------------------
// Builder helpers
// ---------------------------------------------------------------------------

function buildRecipients(addresses = []) {
  return addresses.map((address) => ({
    emailAddress: { address },
  }));
}

function buildAttachments(attachments = []) {
  return attachments.map((attachment) => ({
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: attachment.name,
    contentType: attachment.content_type || "application/octet-stream",
    contentBytes: attachment.content_bytes_base64,
  }));
}

// ---------------------------------------------------------------------------
// Normalizers
// ---------------------------------------------------------------------------

function normalizeMessage(message) {
  return {
    id: message.id,
    subject: message.subject,
    from: message.from?.emailAddress || null,
    sender: message.sender?.emailAddress || null,
    toRecipients: (message.toRecipients || []).map((item) => item.emailAddress),
    ccRecipients: (message.ccRecipients || []).map((item) => item.emailAddress),
    bccRecipients: (message.bccRecipients || []).map((item) => item.emailAddress),
    isRead: message.isRead,
    importance: message.importance,
    receivedDateTime: message.receivedDateTime,
    sentDateTime: message.sentDateTime,
    createdDateTime: message.createdDateTime,
    lastModifiedDateTime: message.lastModifiedDateTime,
    bodyPreview: message.bodyPreview,
    conversationId: message.conversationId,
    parentFolderId: message.parentFolderId,
    webLink: message.webLink,
    body: message.body || null,
    hasAttachments: message.hasAttachments,
    internetMessageId: message.internetMessageId,
  };
}

function normalizeAttachment(attachment) {
  return {
    id: attachment.id,
    name: attachment.name,
    contentType: attachment.contentType,
    size: attachment.size,
    isInline: attachment.isInline,
    lastModifiedDateTime: attachment.lastModifiedDateTime || null,
    contentId: attachment.contentId || null,
    type: attachment["@odata.type"] || null,
    contentBytesBase64: attachment.contentBytes || null,
  };
}

function safeJsonParse(text) {
  if (!text) {
    return null;
  }

  try {
    return JSON.parse(text);
  } catch {
    return { raw: text };
  }
}

function parseNextLink(nextLink) {
  try {
    return new URL(nextLink);
  } catch {
    throw new Error("Invalid next_link URL.");
  }
}

function applyMessageDateFilter(items, { receivedAfter, receivedBefore }) {
  if (!receivedAfter && !receivedBefore) {
    return items;
  }

  return items.filter((item) => {
    if (!item.receivedDateTime) return false;
    const ts = Date.parse(item.receivedDateTime);
    if (Number.isNaN(ts)) return false;
    if (receivedAfter && ts < Date.parse(receivedAfter)) return false;
    if (receivedBefore && ts > Date.parse(receivedBefore)) return false;
    return true;
  });
}

function chunkSummary(nextExpectedRanges) {
  return Array.isArray(nextExpectedRanges) ? nextExpectedRanges : [];
}

function normalizeMailFolder(folder) {
  return {
    id: folder.id,
    displayName: folder.displayName,
    parentFolderId: folder.parentFolderId || null,
    childFolderCount: folder.childFolderCount ?? null,
    totalItemCount: folder.totalItemCount ?? null,
    unreadItemCount: folder.unreadItemCount ?? null,
    isHidden: folder.isHidden ?? false,
  };
}

function inferAttachmentKind(attachment) {
  const name = (attachment.name || "").toLowerCase();
  const contentType = (attachment.contentType || "").toLowerCase();

  if (contentType.includes("pdf") || name.endsWith(".pdf")) {
    return "pdf";
  }

  if (
    contentType.includes("markdown") ||
    name.endsWith(".md") ||
    name.endsWith(".markdown")
  ) {
    return "markdown";
  }

  if (contentType.includes("json") || name.endsWith(".json")) {
    return "json";
  }

  if (
    contentType.startsWith("text/") ||
    name.endsWith(".txt") ||
    name.endsWith(".csv") ||
    name.endsWith(".log")
  ) {
    return "text";
  }

  return "unsupported";
}

async function extractAttachmentText(attachment) {
  const base64 = attachment.contentBytesBase64;
  if (!base64) {
    throw new Error("Attachment content is missing.");
  }

  const buffer = Buffer.from(base64, "base64");
  const kind = inferAttachmentKind(attachment);

  switch (kind) {
    case "markdown":
    case "text":
      return {
        kind,
        text: buffer.toString("utf8"),
      };

    case "json": {
      const raw = buffer.toString("utf8");
      return {
        kind,
        text: JSON.stringify(JSON.parse(raw), null, 2),
      };
    }

    case "pdf": {
      const parsed = await pdfParse(buffer);
      return {
        kind,
        text: (parsed.text || "").trim(),
        metadata: {
          pages: parsed.numpages || null,
          info: parsed.info || null,
        },
      };
    }

    default:
      throw new Error(
        `Unsupported attachment type for text extraction: ${attachment.contentType || attachment.name || "unknown"}`
      );
  }
}

// ---------------------------------------------------------------------------
// GraphMailClient
// ---------------------------------------------------------------------------

export class GraphMailClient {
  constructor() {
    this.tenantId = requireEnv("MS_TENANT_ID");
    this.clientId = requireEnv("MS_CLIENT_ID");
    this.clientSecret = requireEnv("MS_CLIENT_SECRET");
    this.mailboxUser = requireEnv("MS_MAILBOX_USER");
    this.scope = process.env.MS_GRAPH_SCOPE || DEFAULT_SCOPE;
    this.authorityHost = trimSlashes(process.env.MS_AUTHORITY_HOST || DEFAULT_AUTHORITY_HOST);
    this.tokenCache = null;
  }

  async getAccessToken() {
    if (this.tokenCache && this.tokenCache.expiresAt > Date.now() + 60_000) {
      return this.tokenCache.accessToken;
    }

    const tokenUrl = `${this.authorityHost}/${this.tenantId}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: this.clientId,
      client_secret: this.clientSecret,
      scope: this.scope,
      grant_type: "client_credentials",
    });

    const response = await fetch(tokenUrl, {
      method: "POST",
      headers: {
        "content-type": "application/x-www-form-urlencoded",
      },
      body,
    });

    const json = await response.json();
    if (!response.ok) {
      throw new Error(`Failed to acquire access token: ${json.error_description || json.error || response.statusText}`);
    }

    this.tokenCache = {
      accessToken: json.access_token,
      expiresAt: Date.now() + Number(json.expires_in || 3600) * 1000,
    };

    return this.tokenCache.accessToken;
  }

  async request(path, { method = "GET", query, body, headers } = {}) {
    const token = await this.getAccessToken();
    const url = path.startsWith("http://") || path.startsWith("https://")
      ? new URL(path)
      : new URL(`${GRAPH_BASE_URL}${path}`);

    if (query) {
      for (const [key, value] of Object.entries(query)) {
        if (value !== undefined && value !== null && value !== "") {
          url.searchParams.set(key, String(value));
        }
      }
    }

    const response = await fetch(url, {
      method,
      headers: {
        authorization: `Bearer ${token}`,
        accept: "application/json",
        ...(body ? { "content-type": "application/json" } : {}),
        ...headers,
      },
      ...(body ? { body: JSON.stringify(body) } : {}),
    });

    if (response.status === 204) {
      return null;
    }

    const text = await response.text();
    const json = safeJsonParse(text);

    if (!response.ok) {
      // Wrap Graph error to avoid leaking internal API structure
      const graphCode = json?.error?.code || "GraphError";
      const graphMessage = json?.error?.message || response.statusText;
      throw new Error(`[${graphCode}] ${graphMessage}`);
    }

    return json;
  }

  async uploadOpaqueUrl(uploadUrl, { method = "PUT", body, headers } = {}) {
    const response = await fetch(uploadUrl, {
      method,
      headers,
      body,
    });

    if (response.status === 200 || response.status === 201 || response.status === 202) {
      const text = await response.text();
      return safeJsonParse(text);
    }

    const text = await response.text();
    const json = safeJsonParse(text);
    const message = json?.error?.message || response.statusText;
    throw new Error(`Attachment upload failed (${response.status}): ${message}`);
  }

  // -------------------------------------------------------------------------
  // Read operations
  // -------------------------------------------------------------------------

  listMailFolders({ includeHidden = false, top = 50 } = {}) {
    return this.request(`/users/${encodeURIComponent(this.mailboxUser)}/mailFolders`, {
      query: {
        $top: top,
        includeHiddenFolders: includeHidden,
      },
    });
  }

  async listChildMailFolders(parentFolderId = "inbox", { includeHidden = false, top = 200 } = {}) {
    const response = await this.request(
      `/users/${encodeURIComponent(this.mailboxUser)}/mailFolders/${encodeURIComponent(parentFolderId)}/childFolders`,
      {
        query: {
          $top: top,
          includeHiddenFolders: includeHidden,
          $select: "id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount,isHidden",
        },
      }
    );

    return {
      count: response.value.length,
      nextLink: response["@odata.nextLink"] || null,
      folders: response.value.map(normalizeMailFolder),
    };
  }

  async createMailFolder({ displayName, parentFolderId = "inbox", isHidden = false }) {
    const response = await this.request(
      `/users/${encodeURIComponent(this.mailboxUser)}/mailFolders/${encodeURIComponent(parentFolderId)}/childFolders`,
      {
        method: "POST",
        body: {
          displayName,
          isHidden,
        },
      }
    );

    return normalizeMailFolder(response);
  }

  async ensureMailFolder({ displayName, parentFolderId = "inbox", isHidden = false }) {
    const existing = await this.listChildMailFolders(parentFolderId, {
      includeHidden: true,
      top: 200,
    });

    const matched = existing.folders.find(
      (folder) => folder.displayName.toLowerCase() === displayName.toLowerCase()
    );

    if (matched) {
      return {
        created: false,
        folder: matched,
      };
    }

    return {
      created: true,
      folder: await this.createMailFolder({ displayName, parentFolderId, isHidden }),
    };
  }

  async listMessages({
    folderId = "inbox",
    top = 20,
    skip = 0,
    unreadOnly = false,
    receivedAfter,
    receivedBefore,
  } = {}) {
    const filterParts = [];

    if (unreadOnly) {
      filterParts.push("isRead eq false");
    }

    if (receivedAfter) {
      filterParts.push(`receivedDateTime ge ${receivedAfter}`);
    }

    if (receivedBefore) {
      filterParts.push(`receivedDateTime le ${receivedBefore}`);
    }

    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/mailFolders/${encodeURIComponent(folderId)}/messages`, {
      query: {
        $top: top,
        $skip: skip,
        $orderby: "receivedDateTime DESC",
        $select: "id,subject,from,sender,toRecipients,ccRecipients,isRead,importance,receivedDateTime,sentDateTime,bodyPreview,conversationId,parentFolderId,webLink,hasAttachments,internetMessageId",
        ...(filterParts.length ? { $filter: filterParts.join(" and ") } : {}),
      },
    });

    return {
      count: response.value.length,
      nextLink: response["@odata.nextLink"] || null,
      messages: response.value.map(normalizeMessage),
    };
  }

  async listMessagesByNextLink(nextLink) {
    const response = await this.request(parseNextLink(nextLink).toString());

    return {
      count: response.value.length,
      nextLink: response["@odata.nextLink"] || null,
      messages: response.value.map(normalizeMessage),
    };
  }

  async getMessage(messageId) {
    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`, {
      query: {
        $select: "id,subject,from,sender,toRecipients,ccRecipients,bccRecipients,isRead,importance,receivedDateTime,sentDateTime,createdDateTime,lastModifiedDateTime,bodyPreview,conversationId,parentFolderId,webLink,body,hasAttachments,internetMessageId",
      },
    });

    return normalizeMessage(response);
  }

  /**
   * Search messages using Graph $search.
   *
   * Date filtering is done server-side via $filter when possible.
   * Graph does not allow combining $search and $filter in the same request,
   * so we append date predicates as KQL clauses inside the $search query
   * and then post-filter locally as a safety net to ensure correctness.
   */
  async searchMessages({ queryText, top = 20, skip = 0, folderId, receivedAfter, receivedBefore } = {}) {
    // Build KQL query: Graph $search uses KQL syntax.
    // Appending received date constraints keeps filtering on the server side.
    let kql = `"${queryText.replace(/"/g, '\\"')}"`;
    if (receivedAfter) {
      // KQL: received>=2026-01-01
      kql += ` received>=${receivedAfter.split("T")[0]}`;
    }
    if (receivedBefore) {
      kql += ` received<=${receivedBefore.split("T")[0]}`;
    }

    const path = folderId
      ? `/users/${encodeURIComponent(this.mailboxUser)}/mailFolders/${encodeURIComponent(folderId)}/messages`
      : `/users/${encodeURIComponent(this.mailboxUser)}/messages`;

    const response = await this.request(path, {
      query: {
        $top: Math.min(top + skip, 100),
        $search: kql,
        $select: "id,subject,from,sender,toRecipients,ccRecipients,isRead,importance,receivedDateTime,sentDateTime,bodyPreview,conversationId,parentFolderId,webLink,hasAttachments,internetMessageId",
      },
      headers: {
        ConsistencyLevel: "eventual",
      },
    });

    // Post-filter as safety net (KQL date granularity is day-level)
    const items = response.value || [];
    const filtered = applyMessageDateFilter(items, { receivedAfter, receivedBefore });
    const paged = filtered.slice(skip, skip + top);

    return {
      count: paged.length,
      nextLink: response["@odata.nextLink"] || null,
      messages: paged.map(normalizeMessage),
    };
  }

  async searchMessagesByNextLink(nextLink, { receivedAfter, receivedBefore } = {}) {
    const response = await this.request(parseNextLink(nextLink).toString(), {
      headers: {
        ConsistencyLevel: "eventual",
      },
    });

    const items = response.value || [];
    const filtered = applyMessageDateFilter(items, { receivedAfter, receivedBefore });

    return {
      count: filtered.length,
      nextLink: response["@odata.nextLink"] || null,
      messages: filtered.map(normalizeMessage),
    };
  }

  async listAttachments(messageId) {
    const response = await this.request(
      `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/attachments`,
      {
        query: {
          $select: "id,name,contentType,size,isInline,lastModifiedDateTime",
        },
      }
    );

    return {
      count: response.value.length,
      attachments: response.value.map(normalizeAttachment),
    };
  }

  async getAttachment(messageId, attachmentId) {
    const response = await this.request(
      `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`
    );

    return normalizeAttachment(response);
  }

  async readAttachmentText(messageId, attachmentId) {
    const attachment = await this.getAttachment(messageId, attachmentId);
    const extracted = await extractAttachmentText(attachment);

    return {
      id: attachment.id,
      name: attachment.name,
      contentType: attachment.contentType,
      size: attachment.size,
      isInline: attachment.isInline,
      type: attachment.type,
      extracted,
    };
  }

  async addAttachment(messageId, attachment) {
    const response = await this.request(
      `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/attachments`,
      {
        method: "POST",
        body: {
          "@odata.type": "#microsoft.graph.fileAttachment",
          name: attachment.name,
          contentType: attachment.content_type || "application/octet-stream",
          contentBytes: attachment.content_bytes_base64,
        },
      }
    );

    return normalizeAttachment(response);
  }

  async createAttachmentUploadSession(messageId, input) {
    const response = await this.request(
      `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/attachments/createUploadSession`,
      {
        method: "POST",
        body: {
          AttachmentItem: {
            attachmentType: "file",
            name: input.name,
            size: input.size_bytes,
            ...(input.content_type ? { contentType: input.content_type } : {}),
            ...(input.is_inline !== undefined ? { isInline: input.is_inline } : {}),
            ...(input.content_id ? { contentId: input.content_id } : {}),
          },
        },
      }
    );

    return {
      uploadUrl: response.uploadUrl,
      expirationDateTime: response.expirationDateTime,
      nextExpectedRanges: chunkSummary(response.nextExpectedRanges),
      recommendedChunkSizeBytes: MAX_CHUNK_BYTES,
    };
  }

  async uploadAttachmentChunk(uploadUrl, input) {
    const binary = Buffer.from(input.content_bytes_base64, "base64");

    if (binary.length === 0) {
      throw new Error("content_bytes_base64 decoded to an empty chunk.");
    }

    if (binary.length > MAX_CHUNK_BYTES) {
      throw new Error(`Chunk too large: maximum supported chunk size is ${MAX_CHUNK_BYTES} bytes.`);
    }

    const expectedLength = input.end_byte - input.start_byte + 1;
    if (expectedLength !== binary.length) {
      throw new Error(`Chunk length mismatch: expected ${expectedLength} bytes, got ${binary.length}.`);
    }

    const response = await this.uploadOpaqueUrl(uploadUrl, {
      method: "PUT",
      headers: {
        "Content-Length": String(binary.length),
        "Content-Range": `bytes ${input.start_byte}-${input.end_byte}/${input.total_bytes}`,
      },
      body: binary,
    });

    return response?.id
      ? {
          status: "completed",
          attachment: normalizeAttachment(response),
        }
      : {
          status: "in_progress",
          nextExpectedRanges: chunkSummary(response?.nextExpectedRanges),
          expirationDateTime: response?.expirationDateTime || null,
        };
  }

  // -------------------------------------------------------------------------
  // Write operations — all enforce recipient allowlist
  // -------------------------------------------------------------------------

  async sendMail(payload) {
    assertRecipientsAllowed(payload);

    await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/sendMail`, {
      method: "POST",
      body: {
        message: payload,
        saveToSentItems: true,
      },
    });

    return { status: "sent" };
  }

  async createDraft(payload) {
    assertRecipientsAllowed(payload);

    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages`, {
      method: "POST",
      body: payload,
    });

    return normalizeMessage(response);
  }

  async updateDraft(messageId, payload) {
    if (hasRecipientFields(payload)) {
      assertRecipientsAllowed(payload);
    }

    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`, {
      method: "PATCH",
      body: payload,
    });

    return normalizeMessage(response);
  }

  async replyToMessage(messageId, { comment, body }) {
    if (body) {
      // Two-step: createReply draft → patch body → send
      // Draft is cleaned up automatically on send; on failure it remains in Drafts.
      let draftId;
      try {
        const draft = await this.request(
          `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/createReply`,
          { method: "POST" }
        );
        draftId = draft.id;

        assertRecipientsAllowed(draft);

        await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(draftId)}`, {
          method: "PATCH",
          body: { body },
        });

        await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(draftId)}/send`, {
          method: "POST",
        });
      } catch (err) {
        // Best-effort cleanup: delete the orphaned draft if send failed
        if (draftId) {
          await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(draftId)}`, {
            method: "DELETE",
          }).catch(() => {});
        }
        throw err;
      }
    } else {
      const original = await this.request(
        `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`,
        {
          query: {
            $select: "replyTo,from,sender,toRecipients,ccRecipients,bccRecipients",
          },
        }
      );

      const replyPayload = {
        toRecipients: original.replyTo?.length
          ? original.replyTo
          : [original.from || original.sender].filter(Boolean),
      };

      assertRecipientsAllowed(replyPayload);

      await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/reply`, {
        method: "POST",
        body: { comment: comment || "" },
      });
    }

    return { status: "replied" };
  }

  async markMessage(messageId, isRead) {
    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`, {
      method: "PATCH",
      body: { isRead },
    });

    return normalizeMessage(response);
  }

  moveMessage(messageId, destinationFolderId) {
    return this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/move`, {
      method: "POST",
      body: {
        destinationId: destinationFolderId,
      },
    }).then(normalizeMessage);
  }

  async deleteMessage(messageId) {
    await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`, {
      method: "DELETE",
    });

    return { status: "deleted" };
  }

  // -------------------------------------------------------------------------
  // Payload builder (shared by send/draft tools)
  // -------------------------------------------------------------------------

  buildMessagePayload(input) {
    return {
      subject: input.subject,
      body: {
        contentType: input.body_content_type || "HTML",
        content: input.body,
      },
      toRecipients: buildRecipients(input.to || []),
      ccRecipients: buildRecipients(input.cc || []),
      bccRecipients: buildRecipients(input.bcc || []),
      ...(input.reply_to?.length
        ? { replyTo: buildRecipients(input.reply_to) }
        : {}),
      ...(input.attachments?.length
        ? { attachments: buildAttachments(input.attachments) }
        : {}),
      ...(input.importance ? { importance: input.importance } : {}),
    };
  }
}
