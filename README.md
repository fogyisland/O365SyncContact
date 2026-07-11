# Office 365 邮件联系人同步（CSV / Excel）

把一个 CSV 文件或 Excel (.xlsx) 中的联系人镜像同步到 Exchange Online（作为邮件联系人 / MailContact），并通过 SMTP 发送彩色 HTML 同步报告。

## 1. 前置条件
- Windows Server，已装 PowerShell 5.1+
- 安装模块：`Install-Module ExchangeOnlineManagement -Scope AllUsers`
- 若使用 Excel (.xlsx) 源文件，再安装：`Install-Module ImportExcel -Scope AllUsers`

## 2. Entra ID 应用注册（App-only 证书认证）
1. Entra 门户 → 应用注册 → 新注册，记下 Application (client) ID。
2. 生成自签名证书并上传公钥：
   ```powershell
   $c = New-SelfSignedCertificate -Subject "CN=O365ContactSync" -CertStoreLocation "Cert:\LocalMachine\My" -KeyExportPolicy Exportable -NotAfter (Get-Date).AddYears(2)
   Export-Certificate -Cert $c -FilePath .\O365ContactSync.cer   # 上传此 .cer 到应用"证书和密码"
   $c.Thumbprint   # 记入 config.psd1
   ```
3. API 权限 → 添加 `Office 365 Exchange Online` → 应用权限 `Exchange.ManageAsApp` → 授予管理员同意。
4. 将应用分配 Exchange 角色（如"收件人管理员"）：Exchange 管理中心 → 角色 → 管理员角色。

## 3. 配置
复制 `config.sample.psd1` 为 `config.psd1`，填入 AppId、证书指纹、组织域、源文件路径、日志路径、SMTP 参数。

## 4. SMTP
- 内部中继：填 `SmtpServer`/`SmtpPort`，`SmtpCredentialPath` 留空。
- O365 SMTP AUTH（`smtp.office365.com:587`，`SmtpUseSsl=$true`）：先为发件邮箱开启 SMTP AUTH，再用服务账户执行
  `./New-SmtpCredential.ps1 -OutPath D:\ToolDevelop\Office365Sync\smtp.cred` 生成凭据，路径填入 `SmtpCredentialPath`。

## 5. 源文件格式与中文
- 支持 **CSV** 与 **Excel (.xlsx)**；按 `config.psd1` 中 `SourceFile` 的扩展名自动分派。
- 列：Email, DisplayName, FirstName, LastName, Company, Department, Title, Phone, MobilePhone
- 示例文件：`contacts.sample.csv`（CSV）、`contacts.sample.xlsx`（Excel）——可直接复制改名作为你的源文件。
- CSV：**必须存为 UTF-8**（Excel："另存为" → "CSV UTF-8"）。否则中文乱码。
- XLSX：表头行即列名；与 CSV 同样的列名；包含多张工作表时取第一张工作表（导入器默认行为）。

## 6. 计划任务
- 程序：`powershell.exe`
- 参数：`-NoProfile -ExecutionPolicy Bypass -File "D:\ToolDevelop\Office365Sync\Sync-MailContacts.ps1"`
- 以安装了证书且能解密 SMTP 凭据的**同一服务账户**运行。

## 7. 首次试运行
先用一个只含 1-2 行的 CSV/XLSX 跑一次，检查 GAL 与收到的报告邮件，确认无误再放全量。

## 8. 多场景标签（DisplayNameTag）

每个被同步的联系人在 Exchange 中都会带有 `CustomAttribute2 = CSVSync` 标记和形如 `张三 (coremail)` 的 DisplayName 标记（来源 `config.psd1` 中的 `DisplayNameTag`）。当同一份 CSV 需在多套场景下分别同步（例如正式业务标记 `(coremail)`、灰度同步标记 `(sync)`、测试环境标记 `(test)`），可用 `-DisplayNameTag` 参数临时覆盖：

```powershell
# 默认：读 config.psd1 中的 DisplayNameTag（默认 (coremail)）
powershell .\Sync-MailContacts.ps1

# 灰度同步：用 (sync) 标签同步同一份 CSV
powershell .\Sync-MailContacts.ps1 -DisplayNameTag '(sync)'

# 测试环境：用 (test) 标签
powershell .\Sync-MailContacts.ps1 -DisplayNameTag '(test)'
```

约束：

- 标签必须以 `(` 开头、`)` 结尾（含括号），例如 `(coremail)`、`(sync)`、`(test)`。未带括号或空字符串会直接抛错，不会回退到默认值。
- 标签追加是**幂等**的：若 DisplayName 已以 `(tag)` 结尾，不会重复追加；CSV 里手动写过的 `(tag)` 也会被规范化。
- 计划任务中如需固定场景，直接把 `-DisplayNameTag '(sync)'` 加到计划任务参数里即可。

## 9. 安全说明
- 完全镜像同步：源文件中缺失、但带 `CustomAttribute2=CSVSync` 标记的联系人会被删除。
- 脚本绝不触碰无该标记的联系人。请勿手动给非托管联系人打此标记。
