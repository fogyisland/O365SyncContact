# -*- coding: utf-8 -*-
"""Generate Deployment-Guide.docx from the README content + extra detail."""
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = Path(r'D:\ToolDevelop\Office365Sync\Deployment-Guide.docx')

# ---------- 通用样式 ----------
def set_cn_font(run, name='微软雅黑', size=10.5):
    """中文字体(Word 不自动识别 CJK 字符的字体,需显式设置 eastAsia)。"""
    run.font.name = name
    run.font.size = Pt(size)
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)

def add_para(doc, text='', style=None, bold=False, code=False, size=None):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    if text:
        r = p.add_run(text)
        if code:
            set_cn_font(r, 'Consolas', size or 9.5)
            r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
        else:
            set_cn_font(r, size=size or 10.5)
        r.bold = bold
    return p

def add_heading(doc, text, level=1):
    h = doc.add_heading('', level=level)
    r = h.add_run(text)
    sizes = {0: 22, 1: 16, 2: 13, 3: 11.5}
    set_cn_font(r, size=sizes.get(level, 11))
    if level == 0:
        r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    return h

def add_code_block(doc, code):
    """代码块用 Courier New,浅灰背景。"""
    lines = code.split('\n')
    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(line if line else ' ')
        set_cn_font(r, 'Consolas', 9.5)
        r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    table.autofit = True
    # Header
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ''
        p = hdr[i].paragraphs[0]
        r = p.add_run(h)
        set_cn_font(r, '微软雅黑', 10)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.bold = True
        # 蓝底
        tcPr = hdr[i]._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), '1F3A5F')
        tcPr.append(shd)
    # Body
    for ri, row in enumerate(rows):
        cells = table.rows[ri + 1].cells
        for ci, val in enumerate(row):
            cells[ci].text = ''
            p = cells[ci].paragraphs[0]
            r = p.add_run(val)
            set_cn_font(r, '微软雅黑', 9.5)

def add_callout(doc, label, text, color='FFE082'):
    """提示框(单行表,黄色背景)"""
    table = doc.add_table(rows=1, cols=1)
    cell = table.rows[0].cells[0]
    cell.text = ''
    p = cell.paragraphs[0]
    r1 = p.add_run(f'【{label}】')
    set_cn_font(r1, '微软雅黑', 10)
    r1.bold = True
    r1.font.color.rgb = RGBColor(0xE6, 0x53, 0x00)
    r2 = p.add_run(' ' + text)
    set_cn_font(r2, '微软雅黑', 10)
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    tcPr.append(shd)
    doc.add_paragraph()  # 间距

def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(0.5 + level * 0.5)
    r = p.add_run(text)
    set_cn_font(r, '微软雅黑', 10.5)
    return p

def add_numbered(doc, text):
    p = doc.add_paragraph(style='List Number')
    r = p.add_run(text)
    set_cn_font(r, '微软雅黑', 10.5)
    return p

# ---------- 生成文档 ----------
doc = Document()

# 页边距
for section in doc.sections:
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

# 默认样式
style = doc.styles['Normal']
style.font.name = '微软雅黑'
style.font.size = Pt(10.5)
rPr = style.element.get_or_add_rPr()
rFonts = rPr.find(qn('w:rFonts'))
if rFonts is None:
    rFonts = OxmlElement('w:rFonts')
    rPr.append(rFonts)
rFonts.set(qn('w:eastAsia'), '微软雅黑')
rFonts.set(qn('w:ascii'), '微软雅黑')
rFonts.set(qn('w:hAnsi'), '微软雅黑')

# 封面
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = title.add_run('Office 365 邮件联系人同步')
set_cn_font(r, '微软雅黑', 28)
r.bold = True
r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = subtitle.add_run('部署与运维手册')
set_cn_font(r, '微软雅黑', 18)
r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

doc.add_paragraph()
doc.add_paragraph()

# 概要
add_para(doc, '本手册描述如何在 Windows 服务器上部署一套无人值守的 PowerShell 脚本,把本地 CSV/Excel 联系人镜像同步到 Exchange Online(以"邮件联系人"形式),并每次执行后通过 SMTP 发送彩色 HTML 同步报告。', bold=False)

doc.add_paragraph()

# 章节列表(目录手写版)
add_para(doc, '目录', bold=True, size=14)
toc = [
    '1. 前置条件',
    '2. Entra ID 应用注册(App-only 证书认证)',
    '   2.1 创建应用并获取 AppId',
    '   2.2 生成自签名证书(含私钥)',
    '   2.3 上传公钥到 Entra',
    '   2.4 授予 API 权限',
    '   2.5 给应用分配 Exchange 角色',
    '   2.6 部署到其他 Windows 服务器',
    '3. 配置',
    '4. SMTP 配置',
    '5. 源文件格式',
    '6. 计划任务',
    '7. 首次试运行',
    '8. 多场景标签(DisplayNameTag)',
    '9. 安全说明',
    '10. 故障排查',
    '11. 卸载 / 清理',
]
for t in toc:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    r = p.add_run(t)
    set_cn_font(r, '微软雅黑', 10.5)
    if not t.startswith('   '):
        r.bold = True
        r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

doc.add_page_break()

# §1
add_heading(doc, '1. 前置条件', level=1)

add_heading(doc, '1.1 操作系统与 PowerShell', level=2)
add_bullet(doc, 'Windows Server 2016 或更高版本(Windows 10 / 11 也能跑)')
add_bullet(doc, '已装 PowerShell 5.1(系统自带,可通过 $PSVersionTable.PSVersion 验证)')
add_bullet(doc, '不需要管理员权限:所有依赖模块已打包到 ./module/,无需 Install-Module')

add_heading(doc, '1.2 模块布局(已打包到 ./module/)', level=2)
add_para(doc, '项目根目录下的 module/ 文件夹内置:')
add_bullet(doc, 'ExchangeOnlineManagement 3.10.0 —— EXO V3 模块(Connect-ExchangeOnline / New-MailContact / Set-MailContact / Set-Contact / Remove-MailContact / Get-MailContact / Get-Contact)')
add_bullet(doc, 'ImportExcel 7.8.10 —— 可选,仅当 SourceFile 是 .xlsx 时用到')
add_para(doc, 'Sync-MailContacts.ps1 启动时自动把 ./module 加到 $env:PSModulePath 的最前面(优先于系统模块),所以:')
add_bullet(doc, '不污染系统全局模块表')
add_bullet(doc, '不需要管理员权限')
add_bullet(doc, '部署到新机器:整个项目文件夹(含 module/)复制过去即可,免安装')

add_heading(doc, '1.3 网络与权限', level=2)
add_bullet(doc, '服务器能访问 *.office365.com(EXO cmdlet 走这个)')
add_bullet(doc, '服务器能访问 SMTP 服务器(25 端口或 587/465 取决于配置)')
add_bullet(doc, '一个 Entra ID 管理员账号(用于一次性注册应用)')

add_callout(doc, '提示', '如果需要在其他机器上手动下载/更新模块,可执行 ./Bootstrap-Modules.ps1(默认:已存在则跳过;加 -Force 强制重下)。要求目标机器能访问 powershellgallery.com。')

doc.add_page_break()

# §2
add_heading(doc, '2. Entra ID 应用注册(App-only 证书认证)', level=1)
add_para(doc, '整段一次完成。每步都要记下结果。')

add_heading(doc, '2.1 创建应用并获取 AppId', level=2)
add_numbered(doc, '打开 https://entra.microsoft.com → 应用注册 → 新注册')
add_numbered(doc, '名称: O365ContactSync(任意)')
add_numbered(doc, '受支持的帐户类型: 仅此组织目录中的帐户')
add_numbered(doc, '重定向 URI: 留空')
add_numbered(doc, '点 注册')
add_numbered(doc, '在 概述 页记下 应用程序(客户端) ID——就是 config.psd1 的 AppId')
add_callout(doc, '预期结果', '概述页 → "应用程序(客户端) ID" 显示形如 11111111-2222-3333-4444-555555555555 的 GUID。')

add_heading(doc, '2.2 生成自签名证书(含私钥)', level=2)
add_para(doc, '在要部署脚本的服务器上以 管理员 身份执行:')
add_code_block(doc, """$cert = New-SelfSignedCertificate `
    -Subject "CN=O365ContactSync" `
    -CertStoreLocation "Cert:\\LocalMachine\\My" `
    -KeyExportPolicy Exportable `
    -NotAfter (Get-Date).AddYears(2) `
    -KeyUsage DigitalSignature `
    -KeyAlgorithm RSA `
    -KeyLength 2048

# 2) 导出公钥(.cer)→ 上传到 Entra(详见 §2.3)
Export-Certificate -Cert $cert -FilePath .\\O365ContactSync.cer

# 3) 导出证书 + 私钥(.pfx)→ 备份/换机部署用
#    密码会用于将来导入;请妥善记录
$pfxPassword = Read-Host -AsSecureString -Prompt 'Set a PFX password'
Export-PfxCertificate -Cert $cert -FilePath .\\O365ContactSync.pfx -Password $pfxPassword

# 4) 记录指纹(去掉空格)→ 写入 config.psd1 的 CertificateThumbprint
$thumb = ($cert.Thumbprint -replace '\\s','')
Write-Host "Thumbprint: $thumb\"""")

add_para(doc, '预期输出:')
add_code_block(doc, """Subject        : CN=O365ContactSync
Thumbprint     : AABBCCDD11223344556677889900AABBCCDD1122
NotAfter       : 2028/7/11 17:39:00
HasPrivateKey  : True""")

add_callout(doc, '关键点', 'Thumbprint 是 40 位十六进制字符串,就是 config.psd1 的 CertificateThumbprint。只要从同一个 PFX 导入,Thumbprint 在任何 Windows 机器上都保持不变——不同机器之间迁移不需要改配置。')

add_heading(doc, '2.3 上传公钥到 Entra', level=2)
add_numbered(doc, '回到 Entra 门户 → 你的应用 → 证书和密码 → 证书 → 上传证书')
add_numbered(doc, '选择上一步导出的 O365ContactSync.cer')
add_callout(doc, '预期结果', '"证书" 列表中出现一行: Subject=CN=O365ContactSync, NotAfter=2 年后, 包含数字指纹。')

add_heading(doc, '2.4 授予 API 权限', level=2)
add_para(doc, '应用页面 → API 权限 → 添加权限 → 选 Office 365 Exchange Online(若列表中有):')
add_bullet(doc, '应用程序权限 → 勾选 Exchange.ManageAsApp → 添加权限')
add_para(doc, '如果列表中没有 "Office 365 Exchange Online",用 Microsoft Graph 兜底:')
add_bullet(doc, '应用程序权限 → 勾选 Organization.Read.All(足够覆盖 MailContact 的读写)')
add_numbered(doc, '点 为 [你的组织] 授予管理员同意,状态会从 notGranted 变成 granted')
add_callout(doc, '预期结果', '"API 权限" 列表显示新权限,右列状态为 "已授予 (..." + 组织名)。')

add_heading(doc, '2.5 给应用分配 Exchange 角色', level=2)
add_numbered(doc, '打开 https://admin.exchange.microsoft.com → 角色 → 管理员角色')
add_numbered(doc, '新建角色(或编辑现有 Recipient Administrators):')
add_bullet(doc, '名称: O365 Contact Sync')
add_bullet(doc, '权限: Mail Recipients、Recipient Policies(通常已默认勾选)')
add_numbered(doc, '成员:点 + → 选择刚注册的应用 O365ContactSync → 保存')
add_callout(doc, '预期结果', '角色成员列表显示 O365ContactSync 应用项。')

add_heading(doc, '2.6 部署到其他 Windows 服务器', level=2)
add_para(doc, '把 O365ContactSync.pfx 拷到目标机器(用 scp / Copy-Item / U 盘均可,走安全通道),以 管理员 身份执行:')
add_code_block(doc, """# 1) 导入 PFX 到 LocalMachine\\My
$pfxPassword = Read-Host -AsSecureString -Prompt 'PFX password'
Import-PfxCertificate `
    -FilePath .\\O365ContactSync.pfx `
    -CertStoreLocation 'Cert:\\LocalMachine\\My' `
    -Password $pfxPassword `
    -Exportable

# 2) 确认导入成功,记录指纹(应与源机器一致)
Get-ChildItem Cert:\\LocalMachine\\My | Where-Object { $_.Subject -eq 'CN=O365ContactSync' } | Format-List Subject, Thumbprint, NotAfter

# 3) 授权服务账户读取私钥
#    方式 A(GUI 推荐):
#       certlm.msc → 找到指纹对应的证书
#                 → 右键 → 所有任务 → 管理私钥
#                 → 添加 → 输入服务账户名(如 CONTOSO\\svc-o365sync)
#                 → 勾选"读取" → 确定
#    方式 B(PowerShell 全脚本化):
$thumb = '<40 位 Thumbprint,无空格>'
$cert = Get-ChildItem "Cert:\\LocalMachine\\My\\$thumb"
$keyPath = $cert.PrivateKey.CspKeyContainerInfo.UniqueKeyContainerName
$keyFile = Get-ChildItem 'C:\\ProgramData\\Microsoft\\Crypto\\RSA\\MachineKeys\\' | Where-Object { $_.Name -eq $keyPath }
icacls $keyFile.FullName /grant 'CONTOSO\\svc-o365sync:(R)'""")

add_para(doc, '随后在该机器上正常部署本项目(config.psd1 的 CertificateThumbprint 字段 无需修改,因为指纹不变)。')

doc.add_page_break()

# §3
add_heading(doc, '3. 配置', level=1)

add_heading(doc, '3.1 复制示例配置', level=2)
add_code_block(doc, "Copy-Item .\\config.sample.psd1 .\\config.psd1")

add_heading(doc, '3.2 字段说明表', level=2)
add_table(doc, ['字段', '示例值', '说明'], [
    ['AppId', '11111111-2222-3333-4444-555555555555', '§2.1 的 Application (client) ID'],
    ['CertificateThumbprint', 'ABCDEF0123456789... (40 位)', '§2.2 输出的 Thumbprint,去掉空格'],
    ['Organization', 'contoso.onmicrosoft.com', '你的 Microsoft 365 租户域'],
    ['SourceFile', 'D:\\ToolDevelop\\Office365Sync\\contacts.csv', '完整路径,支持 .csv 和 .xlsx'],
    ['LogPath', 'D:\\ToolDevelop\\Office365Sync\\logs', '脚本会自动创建'],
    ['ManagedTag', 'CSVSync', '写到 CustomAttribute2,不要改除非你知道在做什么'],
    ['DisplayNameTag', '(coremail)', '默认同步标签;CLI 可覆盖'],
    ['SmtpServer', 'smtp.contoso.com', '内部中继或 smtp.office365.com'],
    ['SmtpPort', '25 或 587', '587 用于 O365 SMTP AUTH'],
    ['SmtpUseSsl', '$false 或 $true', '587 通常要 SSL'],
    ['SmtpFrom', 'o365sync@contoso.com', '发件邮箱'],
    ['SmtpTo', '@(\'admin@contoso.com\')', '收件人列表'],
    ['SmtpCredentialPath', '\'\' 或路径', '留空 = 内部中继;填 DPAPI 凭据文件'],
])

doc.add_page_break()

# §4
add_heading(doc, '4. SMTP 配置', level=1)

add_heading(doc, '4.1 路径 A:内部中继(无需凭据)', level=2)
add_code_block(doc, """SmtpServer         = 'smtp.contoso.com'
SmtpPort           = 25
SmtpUseSsl         = $false
SmtpCredentialPath = ''   # 留空""")
add_para(doc, '确保中继服务器允许部署服务器 IP 无认证中继。')

add_heading(doc, '4.2 路径 B:Office 365 SMTP AUTH', level=2)
add_para(doc, '第一步:开启发件邮箱的 SMTP AUTH')
add_numbered(doc, 'Exchange 管理中心 → 收件人 → 邮箱 → 找到 o365sync@contoso.com → 编辑')
add_numbered(doc, '邮件功能 → 邮件流设置 → 查看 → 已禁用 改成 已启用 → 保存(默认是禁用的;启用后约 5 分钟生效)')

add_para(doc, '第二步:生成 DPAPI 加密凭据')
add_para(doc, '必须以 运行计划任务的同一服务账户 身份执行:')
add_code_block(doc, ".\\New-SmtpCredential.ps1 -OutPath D:\\ToolDevelop\\Office365Sync\\smtp.cred")
add_para(doc, '会弹窗要求输入 o365sync@contoso.com 的密码。凭据以 DPAPI 加密(同 Windows 用户才能解密),写入 smtp.cred。')

add_para(doc, 'config.psd1 同步改为:')
add_code_block(doc, """SmtpServer         = 'smtp.office365.com'
SmtpPort           = 587
SmtpUseSsl         = $true
SmtpCredentialPath = 'D:\\ToolDevelop\\Office365Sync\\smtp.cred'""")

doc.add_page_break()

# §5
add_heading(doc, '5. 源文件格式', level=1)
add_para(doc, '支持 CSV 与 Excel (.xlsx),按 config.psd1 的 SourceFile 扩展名自动分派。')

add_heading(doc, '5.1 列定义', level=2)
add_table(doc, ['列名', '必填', '校验'], [
    ['Email', '是', '格式 xxx@xxx.xxx;小写、去空格'],
    ['DisplayName', '是', '非空;脚本会追加 (tag)'],
    ['FirstName', '否', '可空'],
    ['LastName', '否', '可空'],
    ['Company', '否', '可空'],
    ['Department', '否', '可空'],
    ['Title', '否', '可空'],
    ['Phone', '否', '可空'],
    ['MobilePhone', '否', '可空'],
])

add_heading(doc, '5.2 示例文件', level=2)
add_para(doc, '仓库已带:')
add_bullet(doc, 'contacts.sample.csv (CSV 格式)')
add_bullet(doc, 'contacts.sample.xlsx (Excel 格式,带表头样式)')
add_code_block(doc, """Copy-Item .\\contacts.sample.csv .\\contacts.csv
# 或
Copy-Item .\\contacts.sample.xlsx .\\contacts.xlsx""")

add_heading(doc, '5.3 中文编码', level=2)
add_bullet(doc, 'CSV:必须存为 UTF-8(Excel 另存为 → "CSV UTF-8 (逗号分隔)(*.csv)"),否则中文乱码')
add_bullet(doc, 'XLSX:直接是 UTF-8 存储,无需额外处理')

add_heading(doc, '5.4 多工作表 XLSX', level=2)
add_para(doc, '脚本只读取 第一个工作表。如果你的 .xlsx 有多张工作表,把要同步的那张移到第一个。')

doc.add_page_break()

# §6
add_heading(doc, '6. 计划任务', level=1)

add_heading(doc, '6.1 安装目录', level=2)
add_para(doc, '把整个项目文件夹放到目标位置,例如:')
add_code_block(doc, """D:\\ToolDevelop\\Office365Sync\\Sync-MailContacts.ps1
D:\\ToolDevelop\\Office365Sync\\MailContactSync.psm1
D:\\ToolDevelop\\Office365Sync\\config.psd1
D:\\ToolDevelop\\Office365Sync\\contacts.csv
D:\\ToolDevelop\\Office365Sync\\smtp.cred        # 可选
D:\\ToolDevelop\\Office365Sync\\module\\          # 内置模块,不要改
D:\\ToolDevelop\\Office365Sync\\logs\\           # 自动创建""")

add_heading(doc, '6.2 服务账户与证书私钥权限', level=2)
add_para(doc, '计划任务用哪个服务账户,该账户必须有:')
add_bullet(doc, '读取 Cert:\\LocalMachine\\My\\<thumbprint> 的私钥')
add_bullet(doc, '读取 config.psd1、contacts.*、smtp.cred 的权限')
add_bullet(doc, '写入 logs\\ 目录的权限')

add_callout(doc, '简化方案', '用 SYSTEM 账户跑计划任务,默认就能读 LocalMachine 证书;但 smtp.cred(DPAPI 加密)解不开,因为 DPAPI 按用户隔离。')

add_callout(doc, '生产推荐', '用 gMSA(Group Managed Service Account)或专用服务账户,证书放 LocalMachine\\My,凭据放文件共享并 ACL 限制。')

add_heading(doc, '6.3 创建计划任务(PowerShell)', level=2)
add_code_block(doc, """$action = New-ScheduledTaskAction `
    -Execute 'powershell.exe' `
    -Argument '-NoProfile -ExecutionPolicy Bypass -File "D:\\ToolDevelop\\Office365Sync\\Sync-MailContacts.ps1"'

$trigger = New-ScheduledTaskTrigger -Daily -At '02:00'

$principal = New-ScheduledTaskPrincipal `
    -UserId 'CONTOSO\\svc-o365sync' `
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
    -Description 'Mirror local contacts to Exchange Online mail contacts'""")

add_callout(doc, '多场景用法', '在 -Argument 末尾加 -DisplayNameTag \'(sync)\' 即可切换同步标签。')

doc.add_page_break()

# §7
add_heading(doc, '7. 首次试运行', level=1)

add_heading(doc, '7.1 准备小批量测试数据', level=2)
add_para(doc, '做一个只含 1-2 行的 contacts.csv 或 contacts.xlsx,例如:')
add_code_block(doc, """Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone
test.user@example.com,Test User,Test,User,Test Corp,QA,Engineer,010-00000000,13800000000""")
add_para(doc, '更新 config.psd1 里的 SourceFile 指向这个测试文件。')

add_heading(doc, '7.2 手动执行一次', level=2)
add_code_block(doc, """cd D:\\ToolDevelop\\Office365Sync
.\\Sync-MailContacts.ps1""")
add_para(doc, '预期:')
add_numbered(doc, '控制台输出同步进度(带时间戳)')
add_numbered(doc, 'logs\\sync-<时间戳>.log 有完整日志')
add_numbered(doc, '收件箱收到一封 HTML 邮件(绿/橙/红配色)')

add_heading(doc, '7.3 在 EAC 验证', level=2)
add_numbered(doc, '打开 https://admin.exchange.com → 收件人 → 联系人')
add_numbered(doc, '应该能看到 Test User:')
add_bullet(doc, 'DisplayName: Test User (coremail)')
add_bullet(doc, 'CustomAttribute2: CSVSync')
add_bullet(doc, '外部电子邮件地址: test.user@example.com')

add_heading(doc, '7.4 切到全量', level=2)
add_para(doc, '测试通过后,把 SourceFile 改回正式文件,重新跑一次即可。')

doc.add_page_break()

# §8
add_heading(doc, '8. 多场景标签(DisplayNameTag)', level=1)
add_para(doc, '每个被同步的联系人在 Exchange 中都会带 CustomAttribute2 = CSVSync 标记和形如 张三 (coremail) 的 DisplayName 标记。同一份 CSV 需在多套场景下分别同步时,用 -DisplayNameTag 参数临时覆盖:')
add_code_block(doc, """# 默认:读 config.psd1 的 DisplayNameTag(默认 (coremail))
powershell .\\Sync-MailContacts.ps1

# 灰度:用 (sync) 标签
powershell .\\Sync-MailContacts.ps1 -DisplayNameTag '(sync)'

# 测试环境:用 (test) 标签
powershell .\\Sync-MailContacts.ps1 -DisplayNameTag '(test)'""")

add_para(doc, '约束:')
add_bullet(doc, '标签必须以 ( 开头、) 结尾(含括号),例如 (coremail)、(sync)、(test)。未带括号或空字符串会 直接抛错,不会回退到默认值')
add_bullet(doc, '标签追加是 幂等 的:若 DisplayName 已以 (tag) 结尾,不会重复追加')
add_bullet(doc, '计划任务中如需固定场景,直接把 -DisplayNameTag \'(sync)\' 加到计划任务的 -Argument 里')

doc.add_page_break()

# §9
add_heading(doc, '9. 安全说明', level=1)
add_bullet(doc, '完全镜像同步:源文件中缺失、但带 CustomAttribute2=CSVSync 标记的联系人会被删除。')
add_bullet(doc, '脚本 绝不 触碰无该标记的联系人。请勿手动给非托管联系人打此标记。')
add_bullet(doc, 'smtp.cred 是 DPAPI 加密,只有创建它的 Windows 账户能解密。换账户或换机器要重新生成。')
add_bullet(doc, '备份建议:每次全量同步前,把 contacts.csv 留一份时间戳备份(计划任务的 pre-action 脚本里加一行 Copy-Item 即可)。')

doc.add_page_break()

# §10
add_heading(doc, '10. 故障排查', level=1)
add_table(doc, ['症状', '可能原因', '解决'], [
    ['收件箱没收到报告邮件', 'SMTP 凭据过期 / 端口被防火墙挡 / SmtpTo 为空', '看 logs\\sync-*.log;telnet SmtpServer SmtpPort 验证连通性'],
    ['中文乱码(邮件或日志)', '编码不是 UTF-8', 'CSV 必须 UTF-8;脚本本身用 UTF-8 BOM 保存(已带 BOM)'],
    ['Import-ContactFile 报 源文件不存在', '路径打错 / 服务账户无权读', 'Test-Path 用服务账户身份验证'],
    ['Excel 报 未找到 ImportExcel 模块', '没装模块', '确认 ./module/ImportExcel/ 子目录存在;或运行 Bootstrap-Modules.ps1'],
    ['EXO 报 AccessDenied', '应用没被授予 Exchange 角色', '回 §2.5'],
    ['EXO 报 certificate not found', '证书私钥服务账户读不到', '回 §6.2;或用 SYSTEM 账户(但 smtp.cred 解不开)'],
    ['DisplayNameTag 必须以 \' 开头', 'CLI 参数没带括号', '-DisplayNameTag \'(sync)\' 不是 -DisplayNameTag sync'],
    ['Import-Excel: 无法对参数 WorksheetName 执行参数验证', '旧版本不支持 $null', '已修复:不传 WorksheetName,默认取第一张表'],
    ['Import-Excel: 找不到与参数名称 LiteralPath 匹配的参数', 'ImportExcel 7.x 用 -Path', '已修复:用 -Path $Path'],
])
add_para(doc, '日志保留在 logs\\sync-<yyyyMMdd-HHmmss>.log,文件不会自动清理,按需归档。')

doc.add_page_break()

# §11
add_heading(doc, '11. 卸载 / 清理', level=1)

add_heading(doc, '11.1 删除所有托管联系人', level=2)
add_code_block(doc, """# 1. 把 SourceFile 改成空文件(只剩表头)
'Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone' | Out-File -Encoding utf8 empty.csv
# 2. 改 config.psd1 的 SourceFile = '...empty.csv',再跑脚本
.\\Sync-MailContacts.ps1""")
add_para(doc, '所有带 CustomAttribute2=CSVSync 的联系人会被镜像删除。')

add_heading(doc, '11.2 移除计划任务', level=2)
add_code_block(doc, "Unregister-ScheduledTask -TaskName 'O365 MailContact Sync' -Confirm:$false")

add_heading(doc, '11.3 删除 Entra 应用与证书', level=2)
add_para(doc, 'Entra 管理中心 → 应用注册 → 选 O365ContactSync → 删除。')
add_para(doc, '服务器上:')
add_code_block(doc, "Remove-Item \"Cert:\\LocalMachine\\My\\<thumbprint>\"")

add_heading(doc, '11.4 删除 DPAPI 凭据', level=2)
add_code_block(doc, "Remove-Item .\\smtp.cred")

# 页脚
doc.add_paragraph()
doc.add_paragraph()
foot = doc.add_paragraph()
foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = foot.add_run('— 本手册结束 —')
set_cn_font(r, '微软雅黑', 10)
r.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

# 保存
doc.save(OUT)
print(f'Wrote: {OUT}')
print(f'Size : {OUT.stat().st_size} bytes')
print(f'Para : {len(doc.paragraphs)}')