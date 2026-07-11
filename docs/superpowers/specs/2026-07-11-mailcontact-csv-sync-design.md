# 本地 CSV 同步到 Office 365 全局邮件联系人 — 设计文档

日期：2026-07-11
状态：已确认，待编写实现计划

## 1. 目标与范围

在本地 Windows Server 上，通过 PowerShell 脚本把一份本地 CSV 文件同步为 Office 365
（Exchange Online）的**全局邮件联系人（GAL Mail Contacts）**，以计划任务无人值守方式运行，
并在每次执行后向管理员发送带配色的 HTML 汇总邮件。全程正确处理中文编码。

**范围内：** GAL 邮件联系人的创建、更新、删除（完全镜像同步）。
**范围外：** 用户邮箱内的个人通讯录、Azure AD 用户/组管理（那些需要 Microsoft Graph）。

## 2. 技术选型

- **联系人操作：** Exchange Online Management 模块（EXO V3），使用
  `New-MailContact` / `Set-MailContact` / `Set-Contact` / `Remove-MailContact` / `Get-MailContact`。
  邮件联系人是 Exchange 原生收件人对象，EXO cmdlet 属性覆盖最全。
- **认证：** 证书 App-only 无人值守登录
  （`Connect-ExchangeOnline -CertificateThumbprint -AppId -Organization`），
  底层走 Entra ID OAuth，适合计划任务。
- **发信：** SMTP（用户指定）。见第 6 节前置约束。
- **不使用 Microsoft Graph：** 目标为 GAL 邮件联系人，Exchange 即正解。

## 3. 整体流程

```
1. 读配置（AppId / 证书指纹 / 租户域名 / CSV 路径 / 日志路径 / 标记属性 / SMTP 参数）
2. Connect-ExchangeOnline  (证书 App-only 无人值守登录)
3. Import-Csv 读本地 CSV  (显式 UTF-8 编码, 解决中文乱码)
4. 校验每行 (邮箱格式、必填字段)，跳过坏行并记日志 + 计入失败
5. Get-MailContact 拉取"本脚本管理的"现有邮件联系人 (靠 CustomAttribute2 标记过滤)
6. 三方比对 (CSV vs O365)：
      - CSV 有、O365 无      -> New-MailContact + Set-Contact  (打标记)
      - 两边都有、属性不同   -> Set-MailContact / Set-Contact 更新
      - O365 有、CSV 无      -> Remove-MailContact  (镜像删除)
7. 写带时间戳的 UTF-8 日志；组装 HTML 报告并经 SMTP 发送；输出汇总计数
```

## 4. 关键安全设计 — 托管标记

完全镜像同步（含删除）的最大风险是误删非本脚本管理的联系人。

- 脚本给自己创建的每个联系人打标记 **`CustomAttribute2 = "CSVSync"`**（值可配置）。
  - 使用 `CustomAttribute2` 而非 `CustomAttribute1`，把 `CustomAttribute1` 留给其他特定用途。
- 第 5 步只 `Get-MailContact` 过滤出带该标记的联系人参与比对与删除。
- **手动创建的、或其他来源的 GAL 联系人永远不会被本脚本删除。** 脚本只对自己管的那批负责。
- 幂等：重复运行结果一致。

## 5. CSV 结构与中文编码

### CSV 结构（首行表头，逗号分隔，UTF-8 保存）

| 列名 | 对应属性 | 必填 | 说明 |
|------|----------|------|------|
| `Email` | ExternalEmailAddress | 是 | 唯一标识（比对键） |
| `DisplayName` | DisplayName / Name | 是 | 中文姓名可放这 |
| `FirstName` | FirstName | 否 | |
| `LastName` | LastName | 否 | |
| `Company` | Company | 否 | |
| `Department` | Department | 否 | |
| `Title` | Title | 否 | 职位 |
| `Phone` | Phone | 否 | 办公电话 |
| `MobilePhone` | MobilePhone | 否 | 手机 |

### 中文编码处理（三处都要管）

1. **读 CSV：** `Import-Csv -Path $csv -Encoding UTF8`。CSV 须存为 UTF-8（推荐带 BOM，
   Excel“另存为 CSV UTF-8”即可）。这是中文乱码头号原因（Windows PowerShell 5.1 默认按系统 ANSI 读）。
2. **日志输出：** `Out-File -Encoding UTF8`，脚本头设
   `[Console]::OutputEncoding = [Text.Encoding]::UTF8`，保证控制台/计划任务日志中文不乱。
3. **邮件：** SMTP 发送显式设 SubjectEncoding / BodyEncoding = UTF-8，否则中文主题正文乱码。

## 6. SMTP 邮件报告

### 前置约束（环境需满足其一）

- **内部 SMTP 中继**：本地 Windows Server 若有邮件中继/连接器，最省事，可无认证 IP 白名单；或
- **O365 SMTP AUTH**：`smtp.office365.com:587 STARTTLS`，需为发件邮箱开启 SMTP AUTH
  （租户默认关闭）。凭据用 DPAPI 加密存本地（`Export-Clixml`，仅同一服务账户可解）。

### 可配置 SMTP 参数

`SmtpServer` / `Port` / `UseSsl` / `From` / `To`（可多个）/ 凭据文件路径（可选，内部中继可留空）。

### 邮件正文（HTML，按操作分三个彩色分区）

- 顶部汇总条：本次 新增 X / 修改 Y / 删除 Z / 失败 N，执行时间。
- 🟢 **新增（绿色）**：表格列出 DisplayName / Email
- 🟠 **修改（橙色）**：列出 DisplayName / Email / 改动的字段
- 🔴 **删除（红色）**：列出 DisplayName / Email
- 每次执行都发送（即使无变更，也发“本次无变更”报告，便于确认任务正常运行）。

## 7. 配置、错误处理、交付物

- **配置：** 集中在 `config.psd1`（或脚本顶部 `$Config` 区块），含 AppId、证书指纹、租户域、
  CSV 路径、日志路径、标记属性值、SMTP 参数。
- **错误处理：**
  - 单行失败不中断整体（每条 try/catch），坏行计入“失败”并进邮件。
  - 连接失败或 CSV 缺失则整体退出，并尽力发告警邮件。
- **交付物：**
  - `Sync-MailContacts.ps1` — 主脚本
  - `contacts.sample.csv` — 示例 CSV（含中文样例）
  - `config.sample.psd1` — 示例配置
  - `README.md` — 含 Entra 应用注册、证书生成/上传、Exchange 角色授权、计划任务、SMTP 配置步骤

## 8. 开放/依赖项（实现前需具备）

- Entra ID 已注册应用，上传证书，授予 `Office 365 Exchange Online > Exchange.ManageAsApp`
  应用权限，并将应用分配 Exchange 管理员角色（如“收件人管理”）。
- 运行服务账户本机安装证书（含私钥）。
- 确定 SMTP 走内部中继还是 O365 SMTP AUTH，并准备好对应参数/凭据。
- 已安装 ExchangeOnlineManagement 模块（`Install-Module ExchangeOnlineManagement`）。
