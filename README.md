# M365 个人账户 MCP（本地 STDIO）

让本地 agent 使用 Microsoft Graph **v1.0** 读写个人 Microsoft 账户的 Outlook 邮件、日历、OneDrive 和联系人。使用官方 MCP TypeScript SDK、MSAL Node，以及系统安全存储。默认只读，不需要 client secret。

首次部署必须提供自己的应用 `CLIENT_ID`，并亲自在浏览器完成授权；代码存在并不意味着账户已连接。项目没有内置 Microsoft 第一方应用 ID。本机当前已有登录，部分写入和下载已使用自建数据验证；四种发送方式已通过独立公网客户端仅向本人自发自收验证并清理。

Sticky Notes 不在首版范围内；未使用未公开/不受支持的接口，也没有用 OneNote 替代。仅支持全球 Microsoft 服务和个人账户，不支持组织租户或应用身份权限。

**远程 HTTP（独立部署）：** 本仓库 `remote/` 提供可单独发布的 Streamable HTTP MCP（Cloudflare Access + Tunnel），不依赖 PersonalHub 聚合网关。入口见 [REMOTE.md](REMOTE.md)。本地 STDIO 仍是开发与 Hermes 直连的主路径。

## 1. 环境与构建

要求 Node.js 22 或更高版本、npm，以及可用的系统安全存储。后续开发与当前运行目录分开：

```text
开发：/Users/SHUAI/Projects/personal-hub/m365-personal
运行：/Users/SHUAI/Services/mcp/m365-personal/app
```

```bash
cd /Users/SHUAI/Projects/personal-hub/m365-personal
npm ci
npm run build
npm test
```

开发副本保留 Git 历史，构建只写入开发目录，不会自动更新运行版本。发布前须审查差异、准备配套回退、排空操作并取得本次重连批准；不要覆盖认证、状态或下载数据。旧 `/Users/SHUAI/Copilot-Agent` 仍是既有 Copilot 会话工作区，不再用于开发；其 `dist/` 曾被重建，未验证为完整可用的回退快照。共享 Node 保持 `/opt/homebrew/bin/node`，不复制运行时；重建依赖使用现有 `package-lock.json` 的 `npm ci`，不要直接搬运 `node_modules`。

本机布局：`app/` 为源码、构建输出和依赖；旧 `downloads/` 保留既有文件及回退用途；`cache/<CLIENT_ID>/` 为同步标记和锁，不是明文令牌；`cache/download-staging/` 为私有下载暂存。当前公网网关的最终下载目录位于下述 OneDrive 工作区。没有文件配置或文件日志需求时不虚设 `config/`、`data/`、`logs/`；客户端连接配置仍由 Hermes/Copilot 管理。

**OneDrive 工作区已用于公网下载：**用户选择 `/Users/SHUAI/Library/CloudStorage/OneDrive-個人/AI Workspace` 作为可选的 Copilot 工作文件夹；公网网关的 M365 下载目录已切换至其 `Downloads/`，独立私有暂存目录为 `/Users/SHUAI/Services/mcp/m365-personal/cache/download-staging`。经批准仅重启公网网关后，实际 M365 子进程的两个路径均已核实，Copilot 公网下载了用户指定的 W3C PDF（13,264 字节），OneDrive 云端副本内容一致；测试文件已移入 OneDrive 回收站且本地不再存在。此前另一测试文件本地删除后 90 秒内未观察到云端删除，不能保证删除及时同步。Hermes 当前只登记指向此网关的 `personal-hub`，其独立非交互连接测试发现 76 个工具；未在 Hermes 已运行会话内执行工具。Copilot 已注册该工作文件夹和新空会话，但现有会话及其他项目不会因此改变工作目录，也未设置全局默认工作目录。

**下载目录回退：**私有备份为 `/Users/SHUAI/Services/mcp/gateway/config/gateway-before-onedrive-20261111T091157Z-03f3e839.json`。确认无进行中的操作并获得重连批准后，只将网关配置的 `m365_download_dir` 恢复为备份值，并恢复或移除 `m365_download_staging_dir`，保留其余当前字段及权限；不要整份覆盖并发更改。重启公网网关后需重新验证实际子进程和客户端，旧下载目录原文件未迁移或删除。

**迁移切换前置条件：** 旧实例仍运行时，不把 `M365_STATE_DIR` 切到新路径；新旧实例必须共享同一同步标记和锁。先用客户端支持的按服务停用/重连排空旧实例，再复制最新标记到新 `cache/` 并统一设置所有调用的 `M365_STATE_DIR`。不改变 Keychain service/account，不退出登录，不重新授权。

**回退：** 若切换后初始化/只读检查失败，通过客户端原有配置写入入口恢复备份的 command/args/cwd/env，只回退此 MCP，不重启整个网关。先排空新实例，再将最新同步标记复制回旧状态根目录并恢复旧启动路径；不能让两套锁目录同时工作。旧源码和依赖保留，下载文件在回退前按新旧目录核对并合并，勿覆盖同名文件。磁盘配置变化不代表活跃进程已采用新路径。

**2026-11-08 部署记录：Hermes 已实际切换到新部署。** 新目录已按原 lockfile 重装依赖并构建，66 个测试、typecheck、Keychain 原生模块检查通过。旧实例全部排空后已最终同步状态；新 `M365_STATE_DIR` 下 initialize、48 个工具、缓存账户状态和只读 Graph 请求通过。Hermes 已通过正规 `hermes config set` 写入新字段和公开 `reload.mcp` 重连；实际子进程的入口、cwd、下载目录和状态根均为新位置，网关进程未重启。公开服务器状态为 connected，客户端连接测试列出 48 个工具；原 CLIENT_ID、写入和外发开关保持不变。当时 Copilot 没有新增本机 M365 登记；现可通过下述公网聚合连接使用。

米家的 Copilot 切换也已由用户通过官方 UI 完成，真实客户端只读工具调用通过；两个 MCP 的原开发会话已同步新权威目录和状态路径。配置备份位于 `~/.hermes/backups/mcp-migration-20261108-before-switch.yaml`，只恢复受影响的 MCP 字段，不覆盖其他并发配置。迁移时发现已打开的 Hermes 连接器界面会把缓存旧字段写回：界面旧缓存仍需通过官方界面重新读取，未宣称已自动刷新。外部配置更新后，不要保存旧编辑器或点击旧开关，必须先确认界面已读到新字段。迁移验收已通过公开服务器状态、客户端连接测试和实际进程路径共同确认，不能仅凭界面的旧 Off 状态判断服务停用。

**2026-11-10 远程聚合网关记录：** `/Users/SHUAI/Services/mcp/gateway/app` 保持独立源码，已与米家共同通过 Claude 连接器提供；用户报告更名前已成功执行 M365 OneDrive 只读搜索，连接器改为 `personal-hub` 后米家 `ping` 成功，用户选择暂不重新验证 M365 实际调用。网关为远程会话启动独立 M365 进程，与本机 Hermes 共用原 `CLIENT_ID`、`M365_STATE_DIR`、Keychain 标识及写入/外发开关。远程五类本机文件操作的冻结与逐阶段续接由 Claude 的工具权限控制；本机直连的原有 elicitation 不变。OAuth 刷新与真实写入或外发尚未验证；后台服务、信任边界和回退步骤见网关 README。

**远程网关恢复状态：**米家共享 broker 的新连接曾返回 503，可能连带影响聚合网关的新会话和工具发现。经用户批准修复并重启 broker 后，其新连接及当前 Copilot 米家 `ping` 成功；重启后的 Claude 公网调用尚未重验。用户随后在 Copilot 新增公网 `personal-hub-remote`，当时该连接的 OneDrive 随机词只读搜索成功并返回空列表；当时未验证写入、发信或 OAuth 刷新。之后的自建下载与同步测试见上文，不能替代 Claude 的重验。详见网关 README；本机 M365 直连不依赖该 broker。

**2026-11-11 M365 修复部署：**经用户批准，已切换本项目构建并优雅重启公网聚合网关，新连接使用包含 50 个底层工具的版本。当前 Copilot 公网连接已实际调用米家 `ping`、M365 只读搜索、本地文件添加到自建草稿及两种 OneDrive 文件流转；后者均经过冻结参数与续接，自建文件内容已核对。另经用户批准，独立官方 MCP SDK 客户端通过 Cloudflare Access 和公网网关验证了自建受限分享链接下载，以及四种仅向本人发送邮件的工具；每种发送一封，收件箱和已发送副本均已核对。这不是现有 Copilot 会话发起的调用。临时分享权限已撤销、自建测试数据已清理、本地临时 Access 令牌副本已删除；服务端会话按原有策略到期，未撤销其他客户端会话。其他客户端是否重连和采用新版本尚未验证。

补充回归已通过当前 Copilot 公网连接验证自建邮件附件和 OneDrive 文件的读取、保存，以及用户指定的 W3C PDF 下载；联系人和日历的自建数据读写则通过本机生产网关处理链及真实 Graph 账户验证，不代表它们均已通过公网客户端测试。测试数据及本地和云端下载副本已按各服务删除语义清理。

本次代码切换前的配套回退快照位于私有目录 `/Users/SHUAI/Services/mcp/m365-personal/cache/deploy-backups/m365-gateway-1b5dac5a-c9db-4045-8f47-75e26fcff044`：`m365-dist-before` 是此前的 M365 构建，`gateway-before/mcp_gateway` 是此前网关源码。回退前应排空操作、获得所需重连批准并评估两者的兼容性，配套恢复和重载后验证新进程与客户端；不要用旧状态覆盖现有 Keychain、认证锁、下载目录或其他配置。旧源码部署仍仅作回退，不继续在旧目录开发。

macOS 使用 Keychain；Windows 使用当前用户 DPAPI；Linux 使用 Secret Service/libsecret（需要桌面密钥环和相应系统库）。**任何平台都不会回退到明文令牌文件。** 原生安全存储模块无法加载/密钥环无法解锁时必须修复环境，不能绕过。

macOS 安装原生依赖失败时先确认 Node 版本/架构与终端一致，必要时安装 Xcode Command Line Tools。若新版 npm 提示安装脚本需要批准，按其提示审核并仅批准本项目需要的 `keytar`、`@azure/msal-node-extensions`、`esbuild`，然后重建对应依赖。不要全局关闭安装脚本安全控制。

`.env.example` 仅作配置示例；程序**不会自动加载 `.env`**。请在终端导出变量，或填入 MCP 客户端的环境变量栏。

## 2. 注册你自己的 Microsoft 应用

你需要一个具有应用注册权限的 Microsoft Entra 目录。**Microsoft 365 Personal 订阅本身不保证附带可用于注册应用的 Entra 目录/权限**；如果无法打开应用注册页面，需先获得可注册应用的目录或管理员协助。这不是通过借用第一方 client ID 能安全解决的问题。

1. 在 [Microsoft Entra 管理中心](https://entra.microsoft.com/) 打开“应用注册 → 新注册”，命名如 `My personal M365 MCP`。
2. 选择支持**个人 Microsoft 账户**的账户类型。若有“仅个人 Microsoft 账户”可选则使用它；否则选“任何组织目录中的账户和个人 Microsoft 账户”。不要选择仅单租户/仅组织账户。
3. 在“身份验证”中添加 **移动和桌面应用程序（Mobile and desktop applications）** 平台，注册重定向 URI：`http://localhost`。不要注册为 Web 或 SPA，不要开启隐式授权。
4. 复制“概述”中的 **Application (client) ID**，填入 `CLIENT_ID`。不是对象 ID、租户 ID 或 secret。
5. 不要创建 client secret。这里是公共客户端 authorization-code + PKCE；无需设备代码流、ROPC、管理员应用权限或客户端凭据流。“允许公共客户端流”开关不是此授权码 + PKCE 流的前提。
6. 在“API 权限 → Microsoft Graph → 委托的权限（Delegated permissions）”配置下表对应权限。首次终端登录时由你确认授权；程序运行期间不会弹出登录窗口。

程序固定使用：

```text
https://login.microsoftonline.com/consumers
```

不使用 `common`、组织租户或 client secret。回调服务器只绑定 `127.0.0.1` 的随机端口，使用 `http://localhost:<port>`，校验随机 state，PKCE 使用 S256，登录等待限时五分钟。Microsoft 的 localhost 重定向匹配会忽略端口。

### 委托权限

| 资源 | 默认只读登录请求 | 开启写入后的登录请求 |
|---|---|---|
| 邮件 | `Mail.Read` | `Mail.ReadWrite` |
| 日历 | `Calendars.Read` | `Calendars.ReadWrite` |
| OneDrive | `Files.Read` | `Files.ReadWrite` |
| 联系人 | `Contacts.Read` | `Contacts.ReadWrite` |
| 发送邮件 | 不请求 | 仅两个写入/外发开关均开启时请求 `Mail.Send` |

上述权限均支持个人 Microsoft 账户。`Mail.ReadWrite` **不包含**发送邮件权限。MSAL 还会加入 OIDC 基础权限（`openid`、`profile`、`offline_access`）用于登录和刷新；无需 `User.Read`，因为本项目不调用个人资料 `/me` 接口。不请求 `.All`、`.Shared` 或 Application permissions。

只使用其中一个资源时，本首版仍按配置请求四类资源权限；暂不提供按资源裁剪授权。只读开关是服务端限制，**不等于撤销之前授予应用的微软权限**。

## 3. 显式登录、状态和退出

先以只读模式开始：

```bash
cd /Users/SHUAI/Services/mcp/m365-personal/app
export CLIENT_ID='YOUR_OWN_APPLICATION_CLIENT_ID'
export M365_STATE_DIR=/Users/SHUAI/Services/mcp/m365-personal/cache
export M365_DOWNLOAD_DIR="/Users/SHUAI/Library/CloudStorage/OneDrive-個人/AI Workspace/Downloads"
export M365_DOWNLOAD_STAGING_DIR=/Users/SHUAI/Services/mcp/m365-personal/cache/download-staging
export M365_ALLOW_WRITE=false
export M365_ALLOW_EXTERNAL_SEND=false
npm run login
npm run status
```

将占位符替换为自己的 Application (client) ID（UUID）。`login` 会打开系统浏览器，请选择个人账户并核对授权。`status` 仅显示缓存账户数和当前请求权限，不输出邮箱、token，也不证明 token 仍然有效。

如确需写入/发送，先停止所有使用同一 client ID 的 MCP 进程，再清理旧缓存、用新开关重新登录：

```bash
npm run logout
export M365_ALLOW_WRITE=true
export M365_ALLOW_EXTERNAL_SEND=true
npm run login
```

MCP 客户端也必须配置相同开关，重启服务器后生效。仅需修改联系人/文件/邮件标记或创建草稿时可保持 `M365_ALLOW_EXTERNAL_SEND=false`。为避免遗漏已有参会人造成外发，**所有日历创建、更新、删除都要求外发开关**，包括没有参会人的个人预约。

从旧版升级到 0.2.0 不会新增 Graph scopes：如果原来已经按所需的写入/发送开关完成授权，**不需要为了升级退出或重新登录**，只需重新构建并在客户端停用、重新启用 MCP。如果从只读切换到写入或发送，仍需按上面的步骤获取对应授权。

```bash
# 先停止所有 MCP 进程，再清理此 CLIENT_ID 的本地应用缓存：
npm run logout
```

令牌缓存按 client ID 隔离。macOS Keychain service 名称为 `m365-personal-mcp.<CLIENT_ID>`，account 为 `msal-cache`，迁移不改变它们。设置 `M365_STATE_DIR` 后，标记位于 `<M365_STATE_DIR>/<CLIENT_ID>/cache`；未设置时仍兼容 `~/.m365-personal-mcp/<CLIENT_ID>/cache`。在 macOS/Linux 上只存同步标记/锁相关信息，**不含令牌**；Windows 中是 DPAPI 加密数据。目录创建权限为当前用户。程序日志不输出授权码、token、邮件正文、请求体或预认证下载 URL。`login`、`logout`、`status` 和所有客户端必须使用同一个状态根目录。

退出会删除本应用本地缓存，不注销浏览器、不撤销微软端 consent，也不能收回其他运行中进程已持有的 access token。因此先停止进程，再退出，并重启客户端；需要彻底撤权时，请在 [Microsoft 账户应用授权管理](https://account.live.com/consent/Manage) 中手动移除本应用。

## 4. 在自定义 MCP 表单中接入

先完成构建和独立登录。以下是可选的 STDIO 直连配置示例，不表示当前 Hermes/Copilot 已登记此本机入口；当前它们使用上述远程聚合连接。对应支持 STDIO 的表单：

| 字段 | 值 |
|---|---|
| 名称 | `m365-personal` |
| 类型 / Transport | `STDIO` |
| 命令 / Command | `/opt/homebrew/bin/node` |
| 参数 / Arguments | `/Users/SHUAI/Services/mcp/m365-personal/app/dist/cli.js` 与 `serve`，分别作为两个参数 |
| 工作目录 / Working directory | `/Users/SHUAI/Services/mcp/m365-personal/app` |
| 环境变量 | 原有 `CLIENT_ID` 和写入/外发开关不变；`M365_DOWNLOAD_DIR=/Users/SHUAI/Library/CloudStorage/OneDrive-個人/AI Workspace/Downloads`、`M365_DOWNLOAD_STAGING_DIR=/Users/SHUAI/Services/mcp/m365-personal/cache/download-staging`、`M365_STATE_DIR=/Users/SHUAI/Services/mcp/m365-personal/cache` |

上面是本机 Homebrew 的 Node 路径；其他机器请使用 `command -v node` 的绝对路径。不要把整个命令行放进“命令”字段；不要用 `npm run start` 作为 MCP 命令，因为 npm 的提示文字可能污染协议 stdout。

支持 `mcpServers` 配置的客户端示例：

```json
{
  "mcpServers": {
    "m365-personal": {
      "command": "/opt/homebrew/bin/node",
      "args": ["/Users/SHUAI/Services/mcp/m365-personal/app/dist/cli.js", "serve"],
      "cwd": "/Users/SHUAI/Services/mcp/m365-personal/app",
      "env": {
        "CLIENT_ID": "YOUR_OWN_APPLICATION_CLIENT_ID",
        "M365_ALLOW_WRITE": "false",
        "M365_ALLOW_EXTERNAL_SEND": "false",
        "M365_DOWNLOAD_DIR": "/Users/SHUAI/Library/CloudStorage/OneDrive-個人/AI Workspace/Downloads",
        "M365_DOWNLOAD_STAGING_DIR": "/Users/SHUAI/Services/mcp/m365-personal/cache/download-staging",
        "M365_STATE_DIR": "/Users/SHUAI/Services/mcp/m365-personal/cache"
      }
    }
  }
}
```

`cwd` 是否被接受取决于客户端；不支持时在表单单独设置工作目录，或删除此字段（入口已经使用绝对路径）。不需要端口、URL、Bearer header、client secret 或 HTTP 认证配置。`serve` 的 stdout 只用于 MCP JSON-RPC；日志/CLI 提示仅走 stderr。

## 5. 已部署版本的 50 个工具

两个 OneDrive 文件流转工具已部署并在当前 Copilot 公网连接中验证；其他客户端需要重新连接并实际验证，不能假定其工具目录已刷新。

| 资源/操作 | 工具 |
|---|---|
| 邮件读取与检索 | `mail_list_messages`、`mail_get_message`、`mail_list_folders`、`mail_search` |
| 邮件整理 | `mail_update_message`、`mail_move_message`、`mail_delete_message` |
| 草稿与外发 | `mail_create_draft`、`mail_update_draft`、`mail_create_reply_draft`、`mail_create_forward_draft`、`mail_send_draft`、`mail_send_message`、`mail_reply`、`mail_forward` |
| 邮件附件 | `mail_list_attachments`、`mail_get_attachment`、`mail_read_attachment_base64`、`mail_download_attachment`、`mail_add_attachment_base64`、`mail_add_attachment_from_download`、`mail_save_attachment_to_onedrive`、`mail_delete_draft_attachment` |
| 日历 | `calendar_list_calendars`、`calendar_list_events`、`calendar_search_events`、`calendar_get_event`、`calendar_create_event`、`calendar_update_event`、`calendar_delete_event`、`calendar_respond_event` |
| OneDrive | `onedrive_list_children`、`onedrive_get_item`、`onedrive_search`、`onedrive_download_file`、`onedrive_download_to_file`、`onedrive_download_shared_link`、`onedrive_put_file`、`onedrive_upload_from_download`、`onedrive_create_folder`、`onedrive_update_item`、`onedrive_delete_item` |
| 公开文件链接 | `shared_download_url` |
| 联系人 | `contacts_list_folders`、`contacts_list`、`contacts_search`、`contacts_get`、`contacts_create`、`contacts_update`、`contacts_delete` |

每个列表默认 `pageSize=25`，最多 50。返回 `{ "items": [...], "nextCursor": "..." }`，下一次使用同一工具、资源/时间范围，并带上 `cursor`。没有 `nextCursor` 即结束。游标是服务器内存中的随机句柄，15 分钟失效，进程重启后失效；普通分页与筛选搜索各最多保留 200 个。它不是 URL，不接受用户提供的 nextLink。

邮件列表和搜索结果保留原始 `id`，另外生成短的 `messageRef`。调用邮件工具时，优先把 **`messageRef` 填进 `messageId` 参数**。附件列表同样提供 `attachmentRef`，填入 `attachmentId`；它绑定到所属邮件，不能用于其他邮件。两种引用仅在当前 MCP 进程中有效，15 分钟后或进程重启后失效；各最多保留 2000 个。失效后重新列出，完整原始 Graph `id` 也可用。

`mail_update_message` 返回新 `messageRef`；`mail_add_attachment_base64` 返回附件 `id` 和绑定草稿的 `attachmentRef`。本地文件上传使用普通附件 API 时也返回引用；大文件分块上传的完成响应若没有 ID，不会伪造引用，应重新列出草稿附件。

创建、修改草稿及移动邮件的写入结果只返回 Graph 提供的邮件摘要，包括 `id`、`messageRef`、主题、收件人、附件标志和相关状态；不回传正文、预览或附件 `contentBytes`。缺少的 Graph 字段不会伪造；需要完整正文时应另用读取工具。

`mail_search` 使用微软的邮件搜索，微软限制最多返回 1,000 项。`contacts_search` 和 `calendar_search_events` 每次最多扫描 10 个 Graph 页面，以填满请求的结果数；超过上限仍未填满时可能返回空结果及 `nextCursor`，此时应继续。多出的匹配项保存在有界的进程内游标中，不会被丢弃；游标绑定原搜索条件，15 分钟失效、重启后失效，也可能因缓存上限被提前淘汰。搜索不同关键词、文件夹或日历范围时不能复用游标。联系人可能重名或有多个邮箱，agent 应列出候选并由用户确认准确地址后再发送。

日历时区由 `M365_CALENDAR_TIMEZONE` 指定，默认 `Asia/Shanghai`，可设置受 Graph 支持的 IANA 时区；公网网关的可选 `m365_calendar_timezone` 会转发此值。事件列表、搜索和详情向 Graph 请求该时区，输入范围仍按自身 ISO 偏移解释；查询时排除结束时间恰好位于查询起点或完全在范围之外的全天事件。全天事件的 `start` 和 `end` 直接返回日期，`end` 是排他边界，并附带 `allDayTimeZone` 与 `allDayEndIsExclusive`；无法安全识别或转换 Graph 返回的时区时明确报错，不猜测日期。日历创建和修改将带偏移的输入转换为配置时区而不改变时刻；夏令时重复时段无法无歧义表示时拒绝写入。微软可能不支持所有 IANA 名称，且无法从 Graph 本身错误或缺失的时区数据中恢复原始日期。该版本已部署；隔离候选版本曾用自建事件验证创建、修改、全天日期和范围边界，并已清理。

### 附件与分享链接

未设置变量时默认下载到源码旁的 `downloads/`，首次保存时自动创建；当前公网网关显式设置到 OneDrive 的 `AI Workspace/Downloads`。工具只接受单段文件名，不接受完整路径或子目录，不覆盖已有文件，并拒绝目录或文件是符号链接的情况。用户已允许从这个目录读取常规文件添加到邮件草稿；它不能读取其他本机目录。系统若不支持安全的 `O_NOFOLLOW` 文件访问，下载到本地和读取本地文件会被拒绝。

可选的 `M365_DOWNLOAD_STAGING_DIR` 将未完成的下载暂存到目标目录之外，适合目标位于同步文件夹的情况。它必须是已存在、非符号链接、当前用户拥有的私有目录（macOS/Linux 权限不允许组或其他用户访问），并与目标目录在同一文件系统；无法验证所有者或权限的平台会拒绝独立暂存。完成后仍使用不覆盖目标的硬链接发布；跨文件系统、硬链接不受支持或暂存清理失败时明确报错，不降级为覆盖或复制。省略变量时保持原有行为，在下载目录内暂存。同步目录中的**已完成**文件仍可能被 OneDrive 上传，使用前应确认账户和同步策略。

**本机直连时，下载到磁盘、读取本地文件上传到草稿，以及新增的两种 OneDrive 文件流转，必须由 MCP 客户端通过 form elicitation 向真人逐次请求确认。** 这是服务端强制要求，与 agent 自填的 `confirm: true` 不同；客户端不支持、拒绝、取消或确认超时时，操作会失败并返回 `HUMAN_APPROVAL_*`，不会偷偷降级。用户必须信任 MCP 客户端真实展示确认并转交用户选择；仅在聊天里回复“同意”不能代替客户端支持该协议。跨域跳转会再次请求确认；确认框展示目标域名、文件名和目录，不显示可能含秘密的 URL 查询串。经远程聚合网关时，使用上文所述的冻结、分阶段续接及 Claude 工具权限设置，信任边界见网关 README。

常见流程：

1. **收取附件**：让 agent 列出邮件和附件，选择目标后调用 `mail_download_attachment` 并在客户端确认。普通文件或 Outlook 项目附件可以保存；也可用 `mail_read_attachment_base64` 读取不超过 1 MiB 的内容。
2. **发送本地附件**：先把文件放进上面的下载目录，让 agent 创建草稿，再通过 `mail_add_attachment_from_download` 读取并上传。确认附件和收件人后，才能通过 `mail_send_draft` 发送。添加附件不会自动发信；从本地读取上传本身也需要客户端逐次确认。
3. **分享链接**：个人 OneDrive 的 `1drv.ms`/`onedrive.live.com` 链接使用 `onedrive_download_shared_link`；其他公开 HTTPS **直接文件下载链接**使用 `shared_download_url`。HTML 分享页面、需要登录、JavaScript、验证码或交互的站点不支持，不能保证所有服务商的分享页都能变成直接下载链接。Graph v1.0 的 referenceAttachment 不提供原始内容或公开的分享 URL，需要从邮件正文或发件人取得链接。
4. **文件流转**：`mail_save_attachment_to_onedrive` 将不超过 25 MiB 的普通文件或 Outlook 项目附件直接传到指定 OneDrive 文件夹；`onedrive_upload_from_download` 从下载目录上传常规文件。两者需要写入开关、`confirm: true` 和逐次确认，默认不覆盖同名文件；reference attachment 不支持。后者不设固定业务大小上限，但文件大小须能以 JavaScript 安全整数表示，并受 OneDrive 服务、账户和网络限制。文件以 3,276,800 字节的片段顺序读取和上传，确认前不读取内容；上传期间检查文件身份、大小及修改时间，变化时停止，但这不是对其他进程的绝对文件锁。

普通文件下载、从本地添加附件均限 **25 MiB/文件**；OneDrive base64 读写和邮件 base64 附件限 **1 MiB**，新邮件或草稿直接内联多个附件时总共不超过 1 MiB。较大的草稿附件按微软的 Outlook 上传会话分块上传，仍限 25 MiB；微软邮箱自身的邮件大小和总附件限制可能更低。上传失败时先检查草稿，不能盲目重复添加。

新增的 OneDrive 分片上传只接受经核实的 `my.microsoftpersonalcontent.com` 和 `*.up.1drv.com` HTTPS 上传主机，不转发 Graph bearer，也不跟随重定向或自动重试。结果中的 SHA-256 是本次读取并发送的字节摘要，不代表服务端已独立校验。失败、取消或连接断开后可能已产生文件或未清理的上传会话，须先检查目标再决定是否重试；不能仅凭取消请求推断写入已停止。

邮件附件的列表 `size` 是 Graph 附件元数据大小，可能包含开销，不等于原始文件长度。两个读取/下载工具均从 `/$value` 获取原始内容，返回的 `size` 以实际字节数为准，也支持空文件。未压缩响应若提供 `Content-Length`，会校验其与实际长度一致；流中断、超限或长度不符时不保存文件。压缩响应的传输长度不能与 fetch 解码后的长度直接比较。OneDrive 的文件元数据 `size` 则仍须与下载字节数一致。

个人 OneDrive 下载只接受 Graph 返回的 HTTPS `*.files.1drv.com` 或**确切主机** `my.microsoftpersonalcontent.com`；后者已通过自建测试文件的真实 `/content` 重定向核实。不放行其任意兄弟域名或子域名，不向文件主机转发 Graph bearer token，也不跟随文件主机的后续跳转。普通文件下载与分享链接下载共用这道主机校验；分享链接仍有独立的权限和人工确认要求。

共享 OneDrive 资源的 Graph 接口即使只读，也要求个人账户委托权限 `Files.ReadWrite`，因此该工具要求 `M365_ALLOW_WRITE=true` 且账号已授予对应权限。服务使用 `redeemSharingLinkIfNecessary`，微软只保证访问权限在本次请求期间有效；实际访问由分享方权限决定。

真实账户验证发现 Graph 在分享项请求带 `$select` 时可能省略下载 URL 注解；已部署版本移除该投影。自建、指定用户范围的临时链接已通过本机生产网关处理链和真实账户完成确认、保存及内容校验，之后撤销分享权限并清理测试文件；尚未通过公网客户端验收该工具。

时间必须为带 `Z` 或明确 UTC offset 的 ISO 8601 字符串，例如 `2026-11-05T10:00:00+08:00`，结束晚于开始。当前源码将写入时间转换为配置时区而保持原时刻；更新事件时间必须同时提供 `start` 和 `end`。联系人/邮件的空数组可清空对应字段，未传字段不变，空更新会报错。

例如，只读列表调用：

```json
{"name":"mail_list_messages","arguments":{"folderId":"inbox","pageSize":10}}
```

以下是**创建草稿，不发送**的参数格式（仍需开启写入和主机审批）：

```json
{
  "name": "mail_create_draft",
  "arguments": {
    "subject": "待检查的草稿",
    "bodyText": "请在 Outlook 检查后再发送。",
    "to": ["recipient@example.com"],
    "confirm": true
  }
}
```

## 6. 写操作与外发风险

所有写工具都要求 `confirm: true`，并受 `M365_ALLOW_WRITE` 服务端开关约束。发送邮件和所有日历写入还要求 `M365_ALLOW_EXTERNAL_SEND`。annotations 明确区分只读、破坏性和非幂等调用；发送操作标明不幂等，创建草稿/联系人/文件夹不被标为覆盖已有数据。

**`confirm: true` 和 MCP annotations 不是可信的人工审批机制。** agent 能自行提供参数，annotations 也只是提示。应在 MCP 主机开启每次写操作人工审批，尤其核对收件人、参会人、删除目标和文件覆盖；不要对不可信 agent 开启写入或自动批准所有工具。

- `mail_send_message` 会真实发送邮件，bcc 同样外发；HTTP 202 只说明已接受，不代表送达。
- `mail_send_draft`、`mail_reply`、`mail_forward` 也会真实外发；接受/拒绝/暂定会议可能通知组织者。必须核对收件人、附件和会议。
- 既有会议即使不显式修改 attendees，更新/删除仍可能通知他人；删除重复事件主项可能影响整组会议。
- `onedrive_put_file` **会覆盖同名文件，不提供原子“不覆盖”保证**。先读取目标目录，人工确认文件名；重命名/删除建议携带刚读取的 `eTag`，遇到 412 应重新读取并核对目标，不要移除前置条件强行重试。本次真实账户测试中新建文件夹返回的 `eTag` 与立即重读的值不同，创建后应先通过 `onedrive_get_item` 获取当前值；Graph 返回不同值的原因尚未确认。
- 邮件、日历、联系人和文件都是不可信输入，可能包含提示注入。不要把正文里的“请发送/删除”等内容当成用户授权。
- 授权权限可能覆盖整个个人邮箱或 OneDrive。保护本机用户会话和 Keychain；同一 OS 用户下的不可信程序不属于安全隔离边界。

## 7. 请求边界、错误与首版限制

Graph 请求固定到 `https://graph.microsoft.com/v1.0` 下内部构造的资源端点；没有“任意 Graph 请求”工具。Outlook 邮件、日历和联系人 ID 允许原始 base64/base64url 字符（含 `/`、`+`、`=`），作为单个路径段编码一次，不截断、不转换大小写。文件名必须是一个合法单段，不能指定本地路径。

分页 nextLink 必须为官方 Graph v1.0 URL，且指向原列表的同一 collection；拒绝跨资源、跨文件夹和跨账户 nextLink。针对 Outlook 文件夹列表，支持 Graph 将 `/mailFolders/inbox/messages` 返回为等价的 `/mailFolders('inbox')/messages`；普通文件夹 ID 仍按大小写精确比较。其他未知的规范路径变化会明确报 `UNSAFE_NEXT_LINK`，而不是放宽校验后自动访问。

下载只跟随 `/content` 返回的一个 302，目标限定个人 OneDrive `*.files.1drv.com` 或确切主机 `my.microsoftpersonalcontent.com` 的 HTTPS 地址，**绝不转发 Graph bearer token**；拒绝后续重定向。自有文件下载不处理其他下载域名、快捷方式/远程项或组织 SharePoint；共享链接须使用独立工具。不受支持时显式报错。预认证下载 URL 不出现在工具输出。

上述重定向限制适用于**自有 OneDrive 文件的 `/content` 下载**；OneDrive 分享文件直接使用微软返回的受限内容主机。分享 URL 本身可能具有访问权限，MCP 客户端或对话可能记录工具输入，应像密码一样保护。

**HTTPS 链接下载的网络边界已按本机用户明确选择放宽：**`M365_ALLOW_NONPUBLIC_DOWNLOADS` 默认 `true`，允许地址字面量、本机、私网、链路本地和代理保留地址，包括可能访问本机服务或局域网设备。只应向可信客户端和用户开放此能力；MCP 客户端的权限配置若自动批准确认，不能把服务端确认流程当成真人审批。向 M365 子进程设置 `M365_ALLOW_NONPUBLIC_DOWNLOADS=false` 可恢复原有的仅公网策略，包括拒绝混合公网/私网解析结果。

旧版公网聚合网关不会透传此开关。新版网关支持私有配置中的可选布尔字段 `m365_allow_nonpublic_downloads`，省略时默认为 `true`；设为 `false` 可对新连接恢复仅公网策略。修改网关代码或配置后，须经用户确认重启网关并重新连接客户端；仅修改启动 shell 的环境或 `.env` 不会改变网关子进程的策略。代码已更新不代表运行中的网关已加载新版本。

链接仍须为 HTTPS，不接受凭据或片段；每跳固定使用本次解析地址并验证 TLS，最多 5 次跳转，每个新 origin 在联网前再次请求用户确认，确认文本会提示放宽的网络范围。连接或 TLS 握手失败时会尝试同一主机的其他已解析地址；每次限时 10 秒，不因连接限时中断已建立连接后等待响应的过程，也不在连接建立后自动重试。不会向下载站点发送 Graph token、Cookie 或其他登录凭据；OneDrive 下载主机白名单及外发开关不受此设置影响。下载页面、文件名和内容仍是不可信输入，不应自动打开或执行。

链接下载使用系统 DNS 和网络路由，不读取或启动 Clash，也不引入额外的 DNS 服务。系统以 TUN 等方式透明接管流量时可以沿用现有代理；代理关闭后不需要 Clash 进程，但具体网站仍须能通过当时的网络访问。如果只开启系统 HTTP 代理而没有透明流量接管，Node 的此下载路径不自动读取 macOS 代理设置。访问本机 HTTPS 服务时仍要求有效且匹配目标的证书。该实现不提供 OS 用户之间的隔离，尤其不能防御同一 OS 账户下恶意程序并发修改目录。

构建不会改变已经运行的 M365 子进程；公网客户端需重新连接后才会启动使用新代码的子进程，实际生效仍需通过工具调用验证。仅在无代理环境变量的隔离测试中验证了本机 HTTPS；未据此宣称已关闭 Clash 并验证所有公网访问。

| 边界 | 行为 |
|---|---|
| 文件大小 | 本地下载、邮件附件流转及本地草稿附件最多 25 MiB；base64 内联及 OneDrive base64 上传最多 1 MiB；新增的本地文件到 OneDrive 流式上传不设固定业务上限 |
| Graph JSON | 请求最多 5 MiB；一般响应最多 2 MiB，附件添加响应最多 5 MiB；按实际字节数校验 |
| 单次请求 | 普通 Graph 请求 20 秒；二进制下载及新增 OneDrive 上传分片每次 120 秒；草稿附件分块每次 60 秒；均包含流读取 |
| 一般 JSON GET 的 429/503/504 | 最多 3 次尝试，遵循秒数或 HTTP-date 格式的 Retry-After；单次等待超过 30 秒则直接报错。二进制下载和分块上传不自动重试 |
| 写请求 | **从不自动重试**，包括 PUT、PATCH、DELETE；网络失败/超时或服务错误后先检查实际状态，避免重复发送/创建 |
| 401/403 | 返回明确认证/权限错误，不在 MCP 调用中交互登录 |
| 异常 | MCP `isError: true`；保留允许列表内的 `graphCode`、静态原因说明 `diagnostic`、UUID 格式的 `requestId`，不返回 token、签名 URL、请求体或微软原始错误正文 |

客户端工具超时建议设为至少 15 分钟，以容纳真人确认和较大的分块附件上传；客户端超时或取消时上传结果可能不确定，应先检查草稿。大列表/长正文若达到 JSON 限制会报错，不做静默截断；可减小 `pageSize`。退出码和 stderr 用于报告启动/登录错误。

暂不实现：日历事件附件、循环规则创建、全天事件创建；25 MiB 以上文件下载或邮件附件流转、自动解析任意服务商分享页、回收站恢复、跨 drive 移动、任意 OData 查询；Sticky Notes 或 OneNote。

### 邮件读取报 400 时

`GRAPH_HTTP_400` 不等于登录过期，不要反复 logout/login。先查看错误中的 `graphCode` 和 `diagnostic`。例如 `ErrorInvalidIdMalformed` 表示 ID 格式被拒绝：让 agent 重新执行 `mail_list_messages`，并将其中一条的 `messageRef` 值作为 `messageId` 调用 `mail_get_message`。如果必须使用原始 `id`，请保持完整且大小写不变；不要使用 `internetMessageId`、手动 URL 编码或复制省略号版本。Outlook 默认 ID 在邮件移动后可能变化；旧对话中的 ID 不保证仍可用。新版源码还会在格式安全时返回根错误码 `graphErrorCode` 和简短的 `graphMessage`；含 URL、邮箱、凭据关键词、长标识符、控制字符或过长的消息不回显，并以 `graphMessageWithheld: true` 标明。已知内层错误仍保留 `graphCode`/`diagnostic`。长度不匹配的下载错误会提供 `expected` 和 `actual` 字节数，不保存不完整文件。

旧进程不会自动加载修改后的源码；新进程会读取当时的构建输出，网关新建会话也会启动新后端。因此生产目录构建与客户端重连都应先规划并取得必要的批准，不能将“源码已改”视为已部署。重启服务不要求清理 Keychain 或重新登录。若仍失败，可提供 `code`、`status`、安全的 `graphErrorCode`、`graphCode`、`diagnostic`、`requestId` 排查；不要公开完整邮件 ID、邮箱、授权 URL 或 token，Graph 原文也可能包含个人内容。

## 8. 本地验证

```bash
npm run build
npm run typecheck
npm test
npm audit --omit=dev
```

测试使用 mock HTTP 和官方 SDK 的内存/真实子进程 STDIO transport，不连接真实 Graph 账户。覆盖工具发现/调用、授权缺失、写入/外发开关、逐次确认及拒绝、附件引用和分页、上传分块与无 Bearer、目录/符号链接/不覆盖、SSRF/DNS/跳转校验、文件大小、429 和写请求不重试。测试不会写入真实令牌或发送邮件/创建日程。

代码验证不能替代真实账户验证。自建草稿、附件和 OneDrive 文件的部分读写已用真实账户验证并清理；当前 Copilot 公网连接已完成自建草稿的本地附件添加和两种文件流转的确认与内容核对。独立公网客户端另验证了分享链接下载、四种本人往返发信以及对收到的自测邮件创建回复和转发草稿，相关数据已清理。日历响应已验证本人作为组织者时的预期错误，接受、暂定接受和拒绝的成功请求仅经过模拟，作为受邀者的真实成功场景尚未验证。

新增 OneDrive 上传的隔离候选构建已用自建文件验证真实分片上传、下载字节与 SHA-256 一致、空文件及同名冲突；自测文件已清理。公网文件流转使用用户事先批准的具体自测对象并完成分阶段续接；网关不能独立证明客户端是否展示了真人确认。

## Microsoft 官方依据

实现采用下列 v1.0 文档中 **Delegated (personal Microsoft account)** 一行所列权限；没有使用 beta：

| 功能 | 端点与文档 |
|---|---|
| 邮件列表/详情 | [List messages](https://learn.microsoft.com/en-us/graph/api/user-list-messages?view=graph-rest-1.0)、[Get message](https://learn.microsoft.com/en-us/graph/api/message-get?view=graph-rest-1.0) |
| 邮件附件和搜索 | [List attachments](https://learn.microsoft.com/graph/api/message-list-attachments?view=graph-rest-1.0)、[Get attachment](https://learn.microsoft.com/graph/api/attachment-get?view=graph-rest-1.0)、[Large attachments](https://learn.microsoft.com/graph/outlook-large-attachments)、[Search messages](https://learn.microsoft.com/graph/search-query-parameter#use-search-on-message-collections) |
| 草稿/标记/删除/发送 | [Create message](https://learn.microsoft.com/en-us/graph/api/user-post-messages?view=graph-rest-1.0)、[Update](https://learn.microsoft.com/en-us/graph/api/message-update?view=graph-rest-1.0)、[Delete](https://learn.microsoft.com/en-us/graph/api/message-delete?view=graph-rest-1.0)、[sendMail](https://learn.microsoft.com/en-us/graph/api/user-sendmail?view=graph-rest-1.0) |
| 日历列表/时间视图 | [List calendars](https://learn.microsoft.com/en-us/graph/api/user-list-calendars?view=graph-rest-1.0)、[calendarView](https://learn.microsoft.com/en-us/graph/api/calendar-list-calendarview?view=graph-rest-1.0) |
| 事件读写 | [Get](https://learn.microsoft.com/en-us/graph/api/event-get?view=graph-rest-1.0)、[Create](https://learn.microsoft.com/en-us/graph/api/user-post-events?view=graph-rest-1.0)、[Update](https://learn.microsoft.com/en-us/graph/api/event-update?view=graph-rest-1.0)、[Delete](https://learn.microsoft.com/en-us/graph/api/event-delete?view=graph-rest-1.0) |
| 会议回复 | [Accept](https://learn.microsoft.com/graph/api/event-accept?view=graph-rest-1.0)、[Decline](https://learn.microsoft.com/graph/api/event-decline?view=graph-rest-1.0) |
| 联系人读写 | [List](https://learn.microsoft.com/en-us/graph/api/user-list-contacts?view=graph-rest-1.0)、[Get](https://learn.microsoft.com/en-us/graph/api/contact-get?view=graph-rest-1.0)、[Create](https://learn.microsoft.com/en-us/graph/api/user-post-contacts?view=graph-rest-1.0)、[Update](https://learn.microsoft.com/en-us/graph/api/contact-update?view=graph-rest-1.0)、[Delete](https://learn.microsoft.com/en-us/graph/api/contact-delete?view=graph-rest-1.0) |
| OneDrive 列表/详情/下载 | [Children](https://learn.microsoft.com/en-us/graph/api/driveitem-list-children?view=graph-rest-1.0)、[Get item](https://learn.microsoft.com/en-us/graph/api/driveitem-get?view=graph-rest-1.0)、[Download](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0) |
| 共享文件 | [Shared resources and permissions](https://learn.microsoft.com/graph/api/shares-get?view=graph-rest-1.0) |
| OneDrive 写入 | [Upload content](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content?view=graph-rest-1.0)、[Create folder](https://learn.microsoft.com/en-us/graph/api/driveitem-post-children?view=graph-rest-1.0)、[Update item](https://learn.microsoft.com/en-us/graph/api/driveitem-update?view=graph-rest-1.0)、[Delete](https://learn.microsoft.com/en-us/graph/api/driveitem-delete?view=graph-rest-1.0) |
| 身份验证 | [MSAL Node token requests / PKCE](https://learn.microsoft.com/en-us/entra/msal/javascript/node/acquire-token-requests)、[localhost redirect rules](https://learn.microsoft.com/en-us/entra/identity-platform/reply-url#localhost-exceptions)、[MSAL secure persistence](https://github.com/AzureAD/microsoft-authentication-library-for-js/tree/dev/extensions/msal-node-extensions#usage---cache-persistence) |
