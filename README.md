# YYT 异常件工具

页面托管在 Cloudflare Pages；Pages Functions 将 API 请求转发给 Apps Script，Apps Script 负责访问 Google Sheets。摄像头由 Pages 上的 HTTPS 页面调用。

录入页支持“异常件录入”（工作表“总表”）和“重发件录入”（工作表“重发录入”）；两个工作表都需要存在且使用相同的录入列结构。两种模式使用不同的页面背景和独立的本地待提交列表。

## 部署

1. 将仓库连接到 Cloudflare Pages，设置构建输出目录为 `public`，无需构建命令。`functions/` 保持在项目根目录。
2. 在 Pages 项目的设置中添加服务端环境变量：
   - `APPS_SCRIPT_URL`：Apps Script Web App 的 `/exec` 部署地址。
   - `APPS_SCRIPT_API_KEY`：随机生成的长密钥。不要添加为 `PUBLIC_` 变量，也不要写进前端代码。
3. 在 Apps Script 项目设置的脚本属性中添加 `CLOUDFLARE_API_KEY`，值与 `APPS_SCRIPT_API_KEY` 完全相同。
4. 部署 Apps Script 为 Web App：以拥有目标 Spreadsheet 权限的账号执行，并允许任何人访问。公开入口只提供 `doPost` API；没有正确密钥的请求会被拒绝。保留现有 `onEdit` 触发器。
5. 重新部署 Apps Script 后，把其 `/exec` URL 设置为 Pages 的 `APPS_SCRIPT_URL`，再部署 Pages。

密钥轮换时，先同步更新 Apps Script 脚本属性和 Pages 环境变量，然后重新部署 Pages。前端静态文件只包含 Pages API 地址，不包含 Apps Script 密钥。