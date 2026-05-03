import "dotenv/config";

const DEFAULT_SCOPE = "https://graph.microsoft.com/.default";
const DEFAULT_AUTHORITY_HOST = "https://login.microsoftonline.com";
const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";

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

function isWithinDateRange(value, { receivedAfter, receivedBefore }) {
  if (!value) {
    return false;
  }

  const ts = Date.parse(value);
  if (Number.isNaN(ts)) {
    return false;
  }

  if (receivedAfter) {
    const lower = Date.parse(receivedAfter);
    if (!Number.isNaN(lower) && ts < lower) {
      return false;
    }
  }

  if (receivedBefore) {
    const upper = Date.parse(receivedBefore);
    if (!Number.isNaN(upper) && ts > upper) {
      return false;
    }
  }

  return true;
}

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
    const url = new URL(`${GRAPH_BASE_URL}${path}`);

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
      const graphMessage = json?.error?.message || response.statusText;
      const graphCode = json?.error?.code;
      throw new Error(`Graph request failed (${response.status}${graphCode ? ` ${graphCode}` : ""}): ${graphMessage}`);
    }

    return json;
  }

  listMailFolders({ includeHidden = false, top = 50 } = {}) {
    return this.request(`/users/${encodeURIComponent(this.mailboxUser)}/mailFolders`, {
      query: {
        $top: top,
        includeHiddenFolders: includeHidden,
      },
    });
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

  async getMessage(messageId) {
    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`, {
      query: {
        $select: "id,subject,from,sender,toRecipients,ccRecipients,bccRecipients,isRead,importance,receivedDateTime,sentDateTime,createdDateTime,lastModifiedDateTime,bodyPreview,conversationId,parentFolderId,webLink,body,hasAttachments,internetMessageId",
      },
    });

    return normalizeMessage(response);
  }

  async searchMessages({ queryText, top = 20, skip = 0, folderId, receivedAfter, receivedBefore } = {}) {
    const path = folderId
      ? `/users/${encodeURIComponent(this.mailboxUser)}/mailFolders/${encodeURIComponent(folderId)}/messages`
      : `/users/${encodeURIComponent(this.mailboxUser)}/messages`;

    const response = await this.request(path, {
      query: {
        $top: top + skip,
        $skip: skip,
        $search: `"${queryText.replace(/"/g, '\\"')}"`,
        $select: "id,subject,from,sender,toRecipients,ccRecipients,isRead,importance,receivedDateTime,sentDateTime,bodyPreview,conversationId,parentFolderId,webLink,hasAttachments,internetMessageId",
      },
      headers: {
        ConsistencyLevel: "eventual",
      },
    });

    const filtered = (response.value || []).filter((item) =>
      (!receivedAfter && !receivedBefore) ||
      isWithinDateRange(item.receivedDateTime, { receivedAfter, receivedBefore })
    );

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
          $select: "id,name,contentType,size,isInline,lastModifiedDateTime,contentId",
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

  async sendMail(payload) {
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
    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages`, {
      method: "POST",
      body: payload,
    });

    return normalizeMessage(response);
  }

  async updateDraft(messageId, payload) {
    const response = await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}`, {
      method: "PATCH",
      body: payload,
    });

    return normalizeMessage(response);
  }

  async replyToMessage(messageId, { comment, body }) {
    if (body) {
      const draft = await this.request(
        `/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(messageId)}/createReply`,
        {
          method: "POST",
        }
      );

      await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(draft.id)}`, {
        method: "PATCH",
        body: {
          body,
        },
      });

      await this.request(`/users/${encodeURIComponent(this.mailboxUser)}/messages/${encodeURIComponent(draft.id)}/send`, {
        method: "POST",
      });
    } else {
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
