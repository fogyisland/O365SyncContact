# Office 365 邮件联系人同步(CSV / Excel)

把一个 CSV 文件或 Excel (.xlsx) 中的联系人镜像同步到 Exchange Online(作为邮件联系人 / MailContact),并通过 SMTP 发送彩色 HTML 同步报告。

---

## 1. 前置条件

**操作系统与 PowerShell**
- Windows Server 2016 或更高(Windows 10 / 11 也能跑)
- 已装 PowerShell 5.1(系统自带,可通过 `$PSVersionTable.PSVersion` 验证)
- **不需要管理员权限**(所有依赖模块已打包到 `./module/`,无需 `Install-Module`)

**所需 PowerShell 模块(已打包,无需安装)**
项目根目录下有 `module/` 文件夹,内置:
- `ExchangeOnlineManagement` 3.10.0(EXO V3: `Connect-` / `New-` / `Set-` / `Remove-MailContact` 等)
- `ImportExcel` 7.8.10(可选,仅当 `SourceFile` 是 `.xlsx` 时用到)

`Sync-MailContacts.ps1` 启动时自动把 `./module` 加到 `$env:PSModulePath` 的**最前面**(优先于系统模块),所以:
- 不污染系统全局模块表
- 不需要管理员权限
- 部署到新机器:整个项目文件夹(含 `module/`)复制过去即可,免安装

如需刷新到最新版本(以管理员或普通用户 PowerShell 执行):
```powershell
.\Bootstrap-Modules.ps1         # 默认:已存在则跳过
.\Bootstrap-Modules.ps1 -Force  # 强制重新下载
```
要求目标机器能访问 `powershellgallery.com`。

**网络与权限**
- 服务器能访问 `*.office365.com`(EXO cmdlet 走这个)
- 服务器能访问 SMTP 服务器(25 端口或 587/465 取决于配置)
- 一个 Entra ID 管理员账号(用于一次性注册应用)

---

## 2. Entra ID 应用注册(App-only 证书认证)

> 整段一次完成。每步都要记下结果。

### 2.1 创建应用并获取 AppId

1. 打开 [Entra 管理中心](https://entra.microsoft.com) → **应用注册** → **新注册**
2. 名称:`O365ContactSync`(任意)
3. 受支持的帐户类型:**仅此组织目录中的帐户**
4. 重定向 URI:留空
5. 点 **注册**
6. 在 **概述** 页记下 **应用程序(客户端) ID**——就是 `config.psd1` 的 `AppId`

### 2.2 生成自签名证书(含私钥)

在要部署脚本的服务器上以**管理员**身份执行:

```powershell
# 1) 生成证书(私钥存到 Cert:\LocalMachine\My)
$cert = New-SelfSignedCertificate `
    -Subject "CN=O365ContactSync" `
    -CertStoreLocation "Cert:\LocalMachine\My" `
    -KeyExportPolicy Exportable `
    -NotAfter (Get-Date).AddYears(2) `
    -KeyUsage DigitalSignature `
    -KeyAlgorithm RSA `
    -KeyLength 2048

# 2) 导出公钥(.cer)→ 上传到 Entra(详见 §2.3)
Export-Certificate -Cert $cert -FilePath .\O365ContactSync.cer

# 3) 导出证书 + 私钥(.pfx)→ 备份/换机部署用
#    密码会用于将来导入;请妥善记录(密码本 / 密钥保管库)
$pfxPassword = Read-Host -AsSecureString -Prompt 'Set a PFX password (needed at import time)'
Export-PfxCertificate -Cert $cert -FilePath .\O365ContactSync.pfx -Password $pfxPassword

# 4) 记录指纹(去掉空格)→ 写入 config.psd1 的 CertificateThumbprint
$thumb = ($cert.Thumbprint -replace '\s','')
Write-Host "Thumbprint: $thumb"
Write-Host "Thumbprint (no spaces): $thumb"
```

记下输出的 **Thumbprint**(40 位十六进制),就是 `config.psd1` 的 `CertificateThumbprint`。**只要从同一个 PFX 导入,Thumbprint 在任何 Windows 机器上都保持不变** —— 不同机器之间迁移不需要改配置。

> 私钥已自动存到 `Cert:\LocalMachine\My`,运行计划任务的服务账户必须有**读取**该证书私钥的权限(默认管理员和系统账户可以;其他服务账户见 §6.2)。

**生成产物清单**(全部放在安全位置):

| 文件 | 用途 | 保密性 |
|---|---|---|
| `O365ContactSync.cer` | 上传到 Entra 应用 → 证书和密码 | 公钥,可公开 |
| `O365ContactSync.pfx` | 备份 / 部署到其他 Windows 服务器 | **保密**,含私钥 |
| Thumbprint | 写入 `config.psd1` | 公开但要写准 |

---

### 2.3 上传公钥到 Entra

回到 Entra 门户 → 你的应用 → **证书和密码** → **证书** → **上传证书** → 选择上一步导出的 `O365ContactSync.cer`。

### 2.4 授予 API 权限

应用页面 → **API 权限** → **添加权限** → 选 **Office 365 Exchange Online**(若列表中有):

- **应用程序权限** → 勾选 `Exchange.ManageAsApp` → **添加权限**

如果列表中没有 "Office 365 Exchange Online",用 **Microsoft Graph** 兜底:

- **应用程序权限** → 勾选 `Organization.Read.All`(足够覆盖 MailContact 的读写)

点 **为 [你的组织] 授予管理员同意**,状态会从 `notGranted` 变成 `granted`。

### 2.5 给应用分配 Exchange 角色

1. 打开 [Exchange 管理中心](https://admin.exchange.microsoft.com) → **角色** → **管理员角色**
2. 新建角色(或编辑现有 `Recipient Administrators`):
   - 名称:`O365 Contact Sync`
   - 权限:`Mail Recipients`、`Recipient Policies`(通常已默认勾选)
   - **成员**:点 **+** → 选择刚注册的应用 `O365ContactSync` → **保存**

---

### 2.6 部署到其他 Windows 服务器

把 `O365ContactSync.pfx` 拷到目标机器(用 `scp` / `Copy-Item` / U 盘均可,走安全通道),以**管理员**身份执行:

```powershell
# 1) 导入 PFX 到 LocalMachine\My
$pfxPassword = Read-Host -AsSecureString -Prompt 'PFX password'
Import-PfxCertificate `
    -FilePath .\O365ContactSync.pfx `
    -CertStoreLocation 'Cert:\LocalMachine\My' `
    -Password $pfxPassword `
    -Exportable   # 允许后续再导出(便于二次迁移)

# 2) 确认导入成功,记录指纹(应与源机器一致)
Get-ChildItem Cert:\LocalMachine\My | Where-Object { $_.Subject -eq 'CN=O365ContactSync' } | Format-List Subject, Thumbprint, NotAfter

# 3) 授权服务账户读取私钥
#    方式 A(GUI,推荐): certlm.msc → 找到指纹对应的证书
#                                → 右键 → 所有任务 → 管理私钥
#                                → 添加 → 输入服务账户名(如 CONTOSO\svc-o365sync)
#                                → 勾选"读取" → 确定
#    方式 B(PowerShell,完全脚本化):
$thumb = '<40 位 Thumbprint,无空格>'
$cert = Get-ChildItem "Cert:\LocalMachine\My\$thumb"
$keyPath = $cert.PrivateKey.CspKeyContainerInfo.UniqueKeyContainerName
# 容器目录通常在 C:\ProgramData\Microsoft\Crypto\RSA\MachineKeys\
# 用 icacls 给服务账户授权读取该目录下的对应文件
$keyFile = Get-ChildItem 'C:\ProgramData\Microsoft\Crypto\RSA\MachineKeys\' | Where-Object { $_.Name -eq $keyPath }
icacls $keyFile.FullName /grant 'CONTOSO\svc-o365sync:(R)'
```

随后在该机器上正常部署本项目(`config.psd1` 的 `CertificateThumbprint` 字段**无需修改**,因为指纹不变)。

**多机并行运行的限制**

Entra 应用 + 同一份 `O365ContactSync.cer` 公钥允许多台机器上的同一个证书并发认证 —— 但通常这不必要,只在灾备/迁移过渡期使用。生产环境推荐一台机器 + 高可用计划任务。

---

### 3.1 复制示例配置

```powershell
Copy-Item .\config.sample.psd1 .\config.psd1
```

### 3.2 编辑 `config.psd1`

用 VS Code / PowerShell ISE 打开 `config.psd1`,填入以下字段:

| 字段 | 示例值 | 说明 |
|---|---|---|
| `AppId` | `11111111-2222-3333-4444-555555555555` | §2.1 的 Application (client) ID |
| `CertificateThumbprint` | `ABCDEF0123456789...`(40 位) | §2.2 输出的 Thumbprint,去掉空格 |
| `Organization` | `contoso.onmicrosoft.com` | 你的 Microsoft 365 租户域 |
| `SourceFile` | `D:\ToolDevelop\Office365Sync\contacts.csv` | 完整路径,支持 .csv 和 .xlsx |
| `LogPath` | `D:\ToolDevelop\Office365Sync\logs` | 脚本会自动创建 |
| `ManagedTag` | `CSVSync` | 写到 `CustomAttribute2`,**不要改**除非你知道在做什么 |
| `DisplayNameTag` | `(coremail)` | 默认同步标签;CLI 可覆盖 |
| `SmtpServer` | `smtp.contoso.com` | 内部中继或 `smtp.office365.com` |
| `SmtpPort` | `25` 或 `587` | 587 用于 O365 SMTP AUTH |
| `SmtpUseSsl` | `$false` 或 `$true` | 587 通常要 SSL |
| `SmtpFrom` | `o365sync@contoso.com` | 发件邮箱 |
| `SmtpTo` | `@('admin@contoso.com')` | 收件人列表 |
| `SmtpCredentialPath` | `''` 或路径 | 留空 = 内部中继;填 DPAPI 凭据文件 |

---

## 4. SMTP 配置

### 4.1 路径 A:内部中继(无需凭据)

`config.psd1`:
```powershell
SmtpServer         = 'smtp.contoso.com'
SmtpPort           = 25
SmtpUseSsl         = $false
SmtpCredentialPath = ''   # 留空
```

确保中继服务器允许部署服务器 IP 无认证中继。

### 4.2 路径 B:Office 365 SMTP AUTH

**第一步:开启发件邮箱的 SMTP AUTH**

1. Exchange 管理中心 → **收件人** → **邮箱** → 找到 `o365sync@contoso.com` → 编辑
2. **邮件功能** → **邮件流设置** → **查看** → **已禁用** 改成 **已启用** → **保存**
   (默认是禁用的;启用后约 5 分钟生效)

**第二步:生成 DPAPI 加密凭据**

必须以**运行计划任务的同一服务账户**身份执行:
```powershell
.\New-SmtpCredential.ps1 -OutPath D:\ToolDevelop\Office365Sync\smtp.cred
```

会弹窗要求输入 `o365sync@contoso.com` 的密码。凭据以 DPAPI 加密(同 Windows 用户才能解密),写入 `smtp.cred`。

`config.psd1`:
```powershell
SmtpServer         = 'smtp.office365.com'
SmtpPort           = 587
SmtpUseSsl         = $true
SmtpCredentialPath = 'D:\ToolDevelop\Office365Sync\smtp.cred'
```

---

## 5. 源文件格式

支持 **CSV** 与 **Excel (.xlsx)**,按 `config.psd1` 的 `SourceFile` 扩展名自动分派。

### 5.1 列定义(必填)

| 列名 | 必填 | 校验 |
|---|---|---|
| `Email` | 是 | 格式 `xxx@xxx.xxx`;小写、去空格 |
| `DisplayName` | 是 | 非空;脚本会追加 `(tag)` |
| `FirstName` | 否 | 可空 |
| `LastName` | 否 | 可空 |
| `Company` | 否 | 可空 |
| `Department` | 否 | 可空 |
| `Title` | 否 | 可空 |
| `Phone` | 否 | 可空 |
| `MobilePhone` | 否 | 可空 |

### 5.2 示例文件

仓库已带:
- `contacts.sample.csv`(6 行,CSV 格式)
- `contacts.sample.xlsx`(6 行 + 表头样式,Excel 格式)

直接复制改名作为你的源文件:
```powershell
Copy-Item .\contacts.sample.csv .\contacts.csv
# 或
Copy-Item .\contacts.sample.xlsx .\contacts.xlsx
```

### 5.3 中文编码

- **CSV**:必须存为 **UTF-8**(Excel 另存为 → "CSV UTF-8 (逗号分隔)(*.csv)"),否则中文乱码
- **XLSX**:直接是 UTF-8 存储,无需额外处理

### 5.4 多工作表 XLSX

脚本只读取**第一个工作表**。如果你的 .xlsx 有多张工作表,把要同步的那张移到第一个。

---

## 6. 计划任务

### 6.1 安装目录

把整个项目文件夹(包含所有 .ps1 / .psm1 / .psd1 / `contacts.sample.*`)放到目标位置,例:
```
D:\ToolDevelop\Office365Sync\Sync-MailContacts.ps1
D:\ToolDevelop\Office365Sync\MailContactSync.psm1
D:\ToolDevelop\Office365Sync\config.psd1
D:\ToolDevelop\Office365Sync\contacts.csv
D:\ToolDevelop\Office365Sync\smtp.cred   # 可选
D:\ToolDevelop\Office365Sync\logs\      # 自动创建
```

### 6.2 服务账户与证书私钥权限

计划任务用哪个服务账户,该账户必须有:
- **读取** `Cert:\LocalMachine\My\<thumbprint>` 的私钥
- 读取 `config.psd1`、`contacts.*`、`smtp.cred` 的权限
- 写入 `logs\` 目录的权限

**简化方案**:用 **SYSTEM** 账户跑计划任务,默认就能读 LocalMachine 证书;但 `smtp.cred`(DPAPI 加密)解不开,因为 DPAPI 按用户隔离。
**生产推荐**:用 **gMSA(Group Managed Service Account)** 或专用服务账户,证书放 `LocalMachine\My`,凭据放文件共享并 ACL 限制。

### 6.3 创建计划任务(PowerShell)

```powershell
$action = New-ScheduledTaskAction `
    -Execute 'powershell.exe' `
    -Argument '-NoProfile -ExecutionPolicy Bypass -File "D:\ToolDevelop\Office365Sync\Sync-MailContacts.ps1"'

$trigger = New-ScheduledTaskTrigger -Daily -At '02:00'

$principal = New-ScheduledTaskPrincipal `
    -UserId 'CONTOSO\svc-o365sync' `
    -LogonType Password `
    -RunLevel Highest

$settings = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Hours 1) `
    -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 10)

Register-ScheduledTask `
    -TaskName 'O365 MailContact Sync' `
    -Action $action `
    -Trigger $trigger `
    -Principal $principal `
    -Settings $settings `
    -Description 'Mirror local contacts to Exchange Online mail contacts'
```

> 多场景用法:在 `-Argument` 末尾加 `-DisplayNameTag '(sync)'` 即可切换同步标签。

---

## 7. 首次试运行

### 7.1 准备小批量测试数据

做一个只含 1-2 行的 `contacts.csv` 或 `contacts.xlsx`,例如:
```csv
Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone
test.user@example.com,Test User,Test,User,Test Corp,QA,Engineer,010-00000000,13800000000
```

更新 `config.psd1` 里的 `SourceFile` 指向这个测试文件。

### 7.2 手动执行一次

```powershell
cd D:\ToolDevelop\Office365Sync
.\Sync-MailContacts.ps1
```

预期:
1. 控制台输出同步进度(带时间戳)
2. `logs\sync-<时间戳>.log` 有完整日志
3. 收件箱收到一封 HTML 邮件(绿/橙/红配色)

### 7.3 在 EAC 验证

打开 [Exchange 管理中心](https://admin.exchange.com) → **收件人** → **联系人**,应该能看到 `Test User`:
- DisplayName: `Test User (coremail)`
- CustomAttribute2: `CSVSync`
- 外部电子邮件地址:`test.user@example.com`

### 7.4 切到全量

测试通过后,把 `SourceFile` 改回正式文件,重新跑一次即可。

---

## 8. 多场景标签(DisplayNameTag)

每个被同步的联系人在 Exchange 中都会带 `CustomAttribute2 = CSVSync` 标记和形如 `张三 (coremail)` 的 DisplayName 标记。同一份 CSV 需在多套场景下分别同步时,用 `-DisplayNameTag` 参数临时覆盖:

```powershell
# 默认:读 config.psd1 的 DisplayNameTag(默认 (coremail))
powershell .\Sync-MailContacts.ps1

# 灰度:用 (sync) 标签
powershell .\Sync-MailContacts.ps1 -DisplayNameTag '(sync)'

# 测试环境:用 (test) 标签
powershell .\Sync-MailContacts.ps1 -DisplayNameTag '(test)'
```

约束:
- 标签必须以 `(` 开头、`)` 结尾(**含括号**),例如 `(coremail)`、`(sync)`、`(test)`。未带括号或空字符串会**直接抛错**,不会回退到默认值
- 标签追加是**幂等**的:若 DisplayName 已以 `(tag)` 结尾,不会重复追加
- 计划任务中如需固定场景,直接把 `-DisplayNameTag '(sync)'` 加到计划任务的 `-Argument` 里

---

## 9. 安全说明

- **完全镜像同步**:源文件中缺失、但带 `CustomAttribute2=CSVSync` 标记的联系人会被删除。
- 脚本**绝不**触碰无该标记的联系人。请勿手动给非托管联系人打此标记。
- `smtp.cred` 是 DPAPI 加密,**只有创建它的 Windows 账户能解密**。换账户或换机器要重新生成。
- 备份建议:每次全量同步前,把 `contacts.csv` 留一份时间戳备份(计划任务的 pre-action 脚本里加一行 `Copy-Item` 即可)。

---

## 10. 故障排查

| 症状 | 可能原因 | 解决 |
|---|---|---|
| 收件箱没收到报告邮件 | SMTP 凭据过期 / 端口被防火墙挡 / `SmtpTo` 为空 | 看 `logs\sync-*.log`;`telnet SmtpServer SmtpPort` 验证连通性 |
| 中文乱码(邮件或日志) | 编码不是 UTF-8 | CSV 必须 UTF-8;脚本本身用 UTF-8 BOM 保存(已带 BOM) |
| `Import-ContactFile` 报 `源文件不存在` | 路径打错 / 服务账户无权读 | `Test-Path <Path>` 用服务账户身份验证 |
| Excel 报 `未找到 ImportExcel 模块` | 没装模块 | `Install-Module ImportExcel -Scope AllUsers` |
| EXO 报 `AccessDenied` | 应用没被授予 Exchange 角色 | 回 §2.5 |
| EXO 报 `certificate not found` | 证书私钥服务账户读不到 | 回 §6.2;或用 SYSTEM 账户(但 `smtp.cred` 解不开) |
| `DisplayNameTag 必须以 '(' 开头` | CLI 参数没带括号 | `-DisplayNameTag '(sync)'` 不是 `-DisplayNameTag sync` |

日志保留在 `logs\sync-<yyyyMMdd-HHmmss>.log`,文件不会自动清理,按需归档。

---

## 11. 卸载 / 清理

### 11.1 删除所有托管联系人

```powershell
# 1. 把 SourceFile 改成空文件(只剩表头)
# 2. 再跑一次脚本:所有带 CustomAttribute2=CSVSync 的联系人会被镜像删除
'Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone' | Out-File -Encoding utf8 empty.csv
# 改 config.psd1 的 SourceFile = '...empty.csv',再跑脚本
```

### 11.2 移除计划任务

```powershell
Unregister-ScheduledTask -TaskName 'O365 MailContact Sync' -Confirm:$false
```

### 11.3 删除 Entra 应用与证书

Entra 管理中心 → 应用注册 → 选 `O365ContactSync` → 删除。

服务器上:
```powershell
Remove-Item "Cert:\LocalMachine\My\<thumbprint>"
```

### 11.4 删除 DPAPI 凭据

直接删文件:
```powershell
Remove-Item .\smtp.cred
```