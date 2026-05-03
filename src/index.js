import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ErrorCode,
  ListToolsRequestSchema,
  McpError,
} from "@modelcontextprotocol/sdk/types.js";
import { GraphMailClient } from "./graph.js";

const client = new GraphMailClient();

const server = new Server(
  {
    name: "ms-graph-email-mcp",
    version: "0.1.0",
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

const TOOLS = [
  {
    name: "list_mail_folders",
    description: "List available Microsoft 365 mail folders for the configured mailbox.",
    inputSchema: {
      type: "object",
      properties: {
        include_hidden: { type: "boolean", default: false },
        top: { type: "integer", minimum: 1, maximum: 200, default: 50 },
      },
    },
  },
  {
    name: "list_messages",
    description: "List recent messages in a mail folder such as inbox, drafts, sentitems, or deleteditems.",
    inputSchema: {
      type: "object",
      properties: {
        folder_id: { type: "string", default: "inbox" },
        top: { type: "integer", minimum: 1, maximum: 100, default: 20 },
        skip: { type: "integer", minimum: 0, default: 0 },
        unread_only: { type: "boolean", default: false },
        received_after: {
          type: "string",
          description: "Inclusive lower bound in ISO 8601, for example 2026-05-01T00:00:00Z",
        },
        received_before: {
          type: "string",
          description: "Inclusive upper bound in ISO 8601, for example 2026-05-03T23:59:59Z",
        },
      },
    },
  },
  {
    name: "get_message",
    description: "Get full details for a message, including recipients and body.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
      },
      required: ["message_id"],
    },
  },
  {
    name: "search_messages",
    description: "Search messages by keyword with Microsoft Graph search.",
    inputSchema: {
      type: "object",
      properties: {
        query: { type: "string" },
        folder_id: { type: "string" },
        top: { type: "integer", minimum: 1, maximum: 50, default: 20 },
        skip: { type: "integer", minimum: 0, default: 0 },
        received_after: {
          type: "string",
          description: "Optional ISO 8601 lower bound appended to the Graph search query.",
        },
        received_before: {
          type: "string",
          description: "Optional ISO 8601 upper bound appended to the Graph search query.",
        },
      },
      required: ["query"],
    },
  },
  {
    name: "list_attachments",
    description: "List attachment metadata for a message.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
      },
      required: ["message_id"],
    },
  },
  {
    name: "download_attachment",
    description: "Download a message attachment. File attachments include base64 content in contentBytesBase64.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
        attachment_id: { type: "string" },
      },
      required: ["message_id", "attachment_id"],
    },
  },
  {
    name: "send_mail",
    description: "Send a Microsoft 365 email from the configured mailbox.",
    inputSchema: {
      type: "object",
      properties: {
        subject: { type: "string" },
        body: { type: "string" },
        body_content_type: { type: "string", enum: ["Text", "HTML"], default: "HTML" },
        to: { type: "array", items: { type: "string" } },
        cc: { type: "array", items: { type: "string" } },
        bcc: { type: "array", items: { type: "string" } },
        reply_to: { type: "array", items: { type: "string" } },
        importance: { type: "string", enum: ["low", "normal", "high"] },
        attachments: {
          type: "array",
          items: {
            type: "object",
            properties: {
              name: { type: "string" },
              content_type: { type: "string" },
              content_bytes_base64: { type: "string" },
            },
            required: ["name", "content_bytes_base64"],
          },
        },
      },
      required: ["subject", "body", "to"],
    },
  },
  {
    name: "create_draft",
    description: "Create a draft email in the configured mailbox.",
    inputSchema: {
      type: "object",
      properties: {
        subject: { type: "string" },
        body: { type: "string" },
        body_content_type: { type: "string", enum: ["Text", "HTML"], default: "HTML" },
        to: { type: "array", items: { type: "string" } },
        cc: { type: "array", items: { type: "string" } },
        bcc: { type: "array", items: { type: "string" } },
        reply_to: { type: "array", items: { type: "string" } },
        importance: { type: "string", enum: ["low", "normal", "high"] },
        attachments: {
          type: "array",
          items: {
            type: "object",
            properties: {
              name: { type: "string" },
              content_type: { type: "string" },
              content_bytes_base64: { type: "string" },
            },
            required: ["name", "content_bytes_base64"],
          },
        },
      },
      required: ["subject", "body"],
    },
  },
  {
    name: "update_draft",
    description: "Update an existing draft message.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
        subject: { type: "string" },
        body: { type: "string" },
        body_content_type: { type: "string", enum: ["Text", "HTML"] },
        to: { type: "array", items: { type: "string" } },
        cc: { type: "array", items: { type: "string" } },
        bcc: { type: "array", items: { type: "string" } },
        reply_to: { type: "array", items: { type: "string" } },
        importance: { type: "string", enum: ["low", "normal", "high"] },
        attachments: {
          type: "array",
          items: {
            type: "object",
            properties: {
              name: { type: "string" },
              content_type: { type: "string" },
              content_bytes_base64: { type: "string" },
            },
            required: ["name", "content_bytes_base64"],
          },
        },
      },
      required: ["message_id"],
    },
  },
  {
    name: "reply_to_message",
    description: "Reply to a message by comment or explicit body content.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
        comment: { type: "string" },
        body: {
          type: "object",
          properties: {
            contentType: { type: "string", enum: ["Text", "HTML"] },
            content: { type: "string" },
          },
          required: ["contentType", "content"],
        },
      },
      required: ["message_id"],
    },
  },
  {
    name: "mark_message",
    description: "Mark a message as read or unread.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
        is_read: { type: "boolean" },
      },
      required: ["message_id", "is_read"],
    },
  },
  {
    name: "move_message",
    description: "Move a message to another folder.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
        destination_folder_id: { type: "string" },
      },
      required: ["message_id", "destination_folder_id"],
    },
  },
  {
    name: "delete_message",
    description: "Delete a message from the configured mailbox.",
    inputSchema: {
      type: "object",
      properties: {
        message_id: { type: "string" },
      },
      required: ["message_id"],
    },
  },
];

function responseJson(data) {
  return {
    content: [
      {
        type: "text",
        text: JSON.stringify(data, null, 2),
      },
    ],
  };
}

function assertObject(value) {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw new McpError(ErrorCode.InvalidParams, "Expected an object argument payload.");
  }
  return value;
}

function buildMessagePatch(args) {
  const patch = {};

  if ("subject" in args) {
    patch.subject = args.subject;
  }

  if ("body" in args) {
    patch.body = {
      contentType: args.body_content_type || "HTML",
      content: args.body,
    };
  }

  if ("to" in args) {
    patch.toRecipients = (args.to || []).map((address) => ({ emailAddress: { address } }));
  }

  if ("cc" in args) {
    patch.ccRecipients = (args.cc || []).map((address) => ({ emailAddress: { address } }));
  }

  if ("bcc" in args) {
    patch.bccRecipients = (args.bcc || []).map((address) => ({ emailAddress: { address } }));
  }

  if ("reply_to" in args) {
    patch.replyTo = (args.reply_to || []).map((address) => ({ emailAddress: { address } }));
  }

  if ("attachments" in args) {
    patch.attachments = (args.attachments || []).map((attachment) => ({
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: attachment.name,
      contentType: attachment.content_type || "application/octet-stream",
      contentBytes: attachment.content_bytes_base64,
    }));
  }

  if ("importance" in args) {
    patch.importance = args.importance;
  }

  if (Object.keys(patch).length === 0) {
    throw new McpError(ErrorCode.InvalidParams, "No draft fields were provided to update.");
  }

  return patch;
}

server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: TOOLS }));

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const args = assertObject(request.params.arguments || {});

  try {
    switch (request.params.name) {
      case "list_mail_folders":
        return responseJson(await client.listMailFolders({
          includeHidden: args.include_hidden ?? false,
          top: args.top ?? 50,
        }));

      case "list_messages":
        return responseJson(await client.listMessages({
          folderId: args.folder_id ?? "inbox",
          top: args.top ?? 20,
          skip: args.skip ?? 0,
          unreadOnly: args.unread_only ?? false,
          receivedAfter: args.received_after,
          receivedBefore: args.received_before,
        }));

      case "get_message":
        return responseJson(await client.getMessage(args.message_id));

      case "search_messages":
        return responseJson(await client.searchMessages({
          queryText: args.query,
          folderId: args.folder_id,
          top: args.top ?? 20,
          skip: args.skip ?? 0,
          receivedAfter: args.received_after,
          receivedBefore: args.received_before,
        }));

      case "list_attachments":
        return responseJson(await client.listAttachments(args.message_id));

      case "download_attachment":
        return responseJson(await client.getAttachment(args.message_id, args.attachment_id));

      case "send_mail":
        return responseJson(await client.sendMail(client.buildMessagePayload(args)));

      case "create_draft":
        return responseJson(await client.createDraft(client.buildMessagePayload(args)));

      case "update_draft":
        return responseJson(await client.updateDraft(args.message_id, buildMessagePatch(args)));

      case "reply_to_message":
        return responseJson(await client.replyToMessage(args.message_id, {
          comment: args.comment,
          body: args.body,
        }));

      case "mark_message":
        return responseJson(await client.markMessage(args.message_id, args.is_read));

      case "move_message":
        return responseJson(await client.moveMessage(args.message_id, args.destination_folder_id));

      case "delete_message":
        return responseJson(await client.deleteMessage(args.message_id));

      default:
        throw new McpError(ErrorCode.MethodNotFound, `Unknown tool: ${request.params.name}`);
    }
  } catch (error) {
    throw new McpError(
      ErrorCode.InternalError,
      error instanceof Error ? error.message : String(error)
    );
  }
});

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((error) => {
  console.error("Failed to start MCP server:", error);
  process.exit(1);
});
