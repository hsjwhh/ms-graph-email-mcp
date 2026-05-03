# Microsoft Graph Email MCP Server

一个专业的 MCP Server，通过 Microsoft Graph 读写、收发 Microsoft 365 邮件，并从 `.env` 读取认证与邮箱配置。

## 功能

- `list_mail_folders`: 列出邮箱文件夹
- `list_messages`: 列出指定文件夹邮件，支持分页、未读过滤、收件时间范围
- `list_messages_next`: 使用 Graph 返回的完整 `@odata.nextLink` 继续翻页
- `get_message`: 获取单封邮件详情
- `search_messages`: 按关键字搜索邮件，支持分页和时间范围
- `search_messages_next`: 使用 Graph 返回的完整 `@odata.nextLink` 继续翻页
- `list_attachments`: 列出邮件附件元数据
- `download_attachment`: 下载附件内容
- `attach_small_file`: 直接追加 3 MB 以下文件附件
- `create_attachment_upload_session`: 为 3 MB 到 150 MB 附件创建上传会话
- `upload_attachment_chunk`: 按块上传大附件
- `send_mail`: 直接发送邮件
- `create_draft`: 创建草稿
- `update_draft`: 更新草稿内容、收件人或附件
- `reply_to_message`: 回复指定邮件
- `mark_message`: 标记已读/未读
- `move_message`: 移动邮件到其他文件夹
- `delete_message`: 删除邮件

## 环境变量

参考 `.env.example`：

- `MS_TENANT_ID`: Microsoft Entra ID tenant ID
- `MS_CLIENT_ID`: 应用（客户端）ID
- `MS_CLIENT_SECRET`: 客户端密钥
- `MS_MAILBOX_USER`: 要操作的邮箱地址或用户主体名，例如 `alice@contoso.com`
- `MS_GRAPH_SCOPE`: 可选，默认 `https://graph.microsoft.com/.default`
- `MS_AUTHORITY_HOST`: 可选，默认 `https://login.microsoftonline.com`
- `MS_ALLOWED_TO_ADDRESSES`: 可选，允许发送到的邮箱白名单，逗号分隔
- `MS_ALLOWED_TO_DOMAINS`: 可选，允许发送到的域名白名单，逗号分隔

## Azure / Graph 权限要求

推荐使用应用权限（Application Permissions），并完成管理员同意：

- `Mail.ReadWrite`
- `Mail.Send`

如果需要搜索、移动、删除、草稿更新等能力，`Mail.ReadWrite` 是核心权限。
如果只需要发送已存在草稿，`Mail.Send` 单独也可以工作；但本服务涉及读写草稿与邮件，所以通常仍需要 `Mail.ReadWrite`。

生产环境建议：

- 按 Microsoft Learn 建议，使用 Exchange mailbox access policy 或 application access policy，把应用权限限制到特定邮箱，而不是整个租户。
- 同时保留 `MS_ALLOWED_TO_ADDRESSES` / `MS_ALLOWED_TO_DOMAINS`，作为服务侧的第二层收件人控制。

## 启动

```bash
npm install
npm start
```

## Docker

```bash
docker build -t ms-graph-email-mcp .
docker run --rm -i \
  -e MS_TENANT_ID=your-tenant-id \
  -e MS_CLIENT_ID=your-client-id \
  -e MS_CLIENT_SECRET=your-client-secret \
  -e MS_MAILBOX_USER=user@your-domain.com \
  ms-graph-email-mcp
```

## MCP 配置示例

```json
{
  "command": "node",
  "args": ["/absolute/path/to/ms-graph-email-mcp/src/index.js"],
  "env": {
    "MS_TENANT_ID": "your-tenant-id",
    "MS_CLIENT_ID": "your-client-id",
    "MS_CLIENT_SECRET": "your-client-secret",
    "MS_MAILBOX_USER": "user@your-domain.com"
  }
}
```

## OpenClaw 适配

OpenClaw 使用 stdio 方式挂载本地 MCP Server，配置字段是 `command`、`args`、`env`、`cwd`。可直接执行：

```bash
openclaw mcp set ms-graph-email '{
  "command": "node",
  "args": ["src/index.js"],
  "cwd": "/absolute/path/to/ms-graph-email-mcp"
}'
```

也可以参考仓库内的 `openclaw.mcp.json`。

根据 OpenClaw 官方 MCP 文档，stdio server 定义支持 `command`、`args`、`env`、`cwd/workingDirectory` 这些字段。来源：<https://docs.openclaw.ai/cli/mcp>

当前服务入口已经通过 `dotenv` 自动读取项目目录下的 `.env`，所以如果你的 `.env` 就放在仓库根目录，并且 MCP 配置里的 `cwd` 指向这个目录，就不需要在 MCP 配置里重复写 `env`。

## .env 示例

```dotenv
MS_TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
MS_CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
MS_CLIENT_SECRET=replace-with-your-secret
MS_MAILBOX_USER=alice@contoso.com
MS_GRAPH_SCOPE=https://graph.microsoft.com/.default
MS_AUTHORITY_HOST=https://login.microsoftonline.com
```

## 常用调用示例

分页读取收件箱第一页：

```json
{
  "folder_id": "inbox",
  "top": 20
}
```

继续下一页：

```json
{
  "next_link": "https://graph.microsoft.com/v1.0/users/..."
}
```

按时间范围读取未读邮件：

```json
{
  "folder_id": "inbox",
  "unread_only": true,
  "received_after": "2026-05-01T00:00:00Z",
  "received_before": "2026-05-03T23:59:59Z"
}
```

下载附件：

1. 先调用 `list_attachments` 获取 `attachment_id`
2. 再调用 `download_attachment`
3. 返回值里的 `contentBytesBase64` 就是附件内容

上传大附件：

1. 先创建或找到目标 draft `message_id`
2. 调用 `create_attachment_upload_session`
3. 按返回的 `uploadUrl` 多次调用 `upload_attachment_chunk`
4. 每个 chunk 建议不超过 4 MB
5. 返回 `status: completed` 时表示附件已上传完成

## 说明

- 服务默认通过 `stdio` 暴露 MCP。
- `list_messages_next` 和 `search_messages_next` 优先遵循 Microsoft Graph 的 `@odata.nextLink` 分页建议。
- `search_messages` 使用 Microsoft Graph `$search`，会自动带 `ConsistencyLevel: eventual`。该接口本身最多返回 1000 条结果，深分页受 Graph 限制。
- 小附件可直接追加；3 MB 到 150 MB 的附件应使用 upload session。
- 建议不要提交真实 `.env`。
