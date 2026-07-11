# 本地 CSV 同步到 Office 365 邮件联系人 — 实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 用一个无人值守的 PowerShell 脚本把本地 UTF-8 CSV 完全镜像同步为 Exchange Online 的全局邮件联系人，并每次执行后经 SMTP 发送带配色的 HTML 汇总邮件。

**Architecture:** 纯逻辑（CSV 读取校验、差异比对、HTML 报告）放进可用 Pester 单元测试的 `MailContactSync.psm1`；Exchange / SMTP 的 I/O 做成薄封装函数，用 Pester `Mock` 覆盖。主脚本 `Sync-MailContacts.ps1` 负责编排、日志与顶层错误处理。

**Tech Stack:** Windows PowerShell 5.1 / PowerShell 7、ExchangeOnlineManagement (EXO V3)、Pester v5、证书 App-only 认证、SMTP。

## Global Constraints

- 联系人操作只用 Exchange cmdlet：`New-MailContact` / `Set-MailContact` / `Set-Contact` / `Remove-MailContact` / `Get-MailContact` / `Get-Contact`。不使用 Microsoft Graph。
- 托管标记固定用 **`CustomAttribute2`**（默认值 `"CSVSync"`，可配置）。禁止读写 `CustomAttribute1`。
- 完全镜像同步：只对带托管标记的联系人做比对与删除；无标记的联系人绝不触碰。
- 中文编码三处必须显式 UTF-8：`Import-Csv -Encoding UTF8`、日志 `Out-File -Encoding UTF8` + `[Console]::OutputEncoding`、SMTP `SubjectEncoding`/`BodyEncoding = [Text.Encoding]::UTF8`。
- **所有含中文字面量的 `.ps1`/`.psm1` 必须存为 UTF-8 with BOM**：Windows PowerShell 5.1 对无 BOM 的脚本按系统 ANSI(GBK)解码，会把中文变乱码(运行时)。保存后用 `head -c3 file | od -An -tx1` 应为 `ef bb bf`。
- CSV 唯一键 = `Email`（比对时统一小写、去空格）。必填列：`Email`、`DisplayName`。
- **所有本地同步的联系人 DisplayName 末尾追加 ` (coremail)` 标签**（名字+空格+`(coremail)`，如 `张三 (coremail)`），`Name` 跟随 `DisplayName`。标签在比对与写入之前统一施加、且幂等（已含则不重复追加），否则每次运行都会误判为“修改”。标签值可配置 `DisplayNameTag`（默认 `(coremail)`）。
- 单行失败不中断整体；每次执行都发邮件（含"本次无变更"）。
- 邮件配色固定：新增=绿色 `#2e7d32` / 修改=橙色 `#ef6c00` / 删除=红色 `#c62828`。

---

## File Structure

- `MailContactSync.psm1` — 可测试的纯逻辑 + I/O 薄封装函数（导出全部函数）
- `Sync-MailContacts.ps1` — 主编排脚本（读配置、日志、顶层错误处理、调用模块）
- `config.sample.psd1` — 示例配置
- `contacts.sample.csv` — 含中文的示例 CSV
- `tests/MailContactSync.Tests.ps1` — Pester 单元测试
- `New-SmtpCredential.ps1` — 一次性生成 DPAPI 加密凭据文件的小工具
- `README.md` — 部署说明（Entra 应用、证书、Exchange 角色、计划任务、SMTP）

---

## Task 1: 项目脚手架与 Pester 引导

**Files:**
- Create: `MailContactSync.psm1`
- Create: `tests/MailContactSync.Tests.ps1`
- Create: `config.sample.psd1`
- Create: `contacts.sample.csv`

**Interfaces:**
- Produces: 空模块 `MailContactSync.psm1`（后续任务往里加函数）；能跑通的 Pester 测试骨架。

- [ ] **Step 1: 写模块骨架**

创建 `MailContactSync.psm1`：

```powershell
# MailContactSync.psm1 — Office 365 邮件联系人同步逻辑
Set-StrictMode -Version Latest

# 后续任务在此追加函数定义

Export-ModuleMember -Function *-*
```

- [ ] **Step 2: 写示例配置**

创建 `config.sample.psd1`：

```powershell
@{
    # --- Exchange Online 证书 App-only 认证 ---
    AppId              = '00000000-0000-0000-0000-000000000000'
    CertificateThumbprint = 'ABCDEF0123456789ABCDEF0123456789ABCDEF01'
    Organization       = 'contoso.onmicrosoft.com'

    # --- 数据与日志 ---
    CsvPath            = 'D:\ToolDevelop\Office365Sync\contacts.csv'
    LogPath            = 'D:\ToolDevelop\Office365Sync\logs'
    ManagedTag         = 'CSVSync'   # 写入 CustomAttribute2

    # --- SMTP ---
    SmtpServer         = 'smtp.contoso.com'
    SmtpPort           = 25
    SmtpUseSsl         = $false
    SmtpFrom           = 'o365sync@contoso.com'
    SmtpTo             = @('admin@contoso.com')
    SmtpCredentialPath = ''          # 内部中继留空；O365 SMTP AUTH 填 DPAPI 凭据文件路径
}
```

- [ ] **Step 3: 写含中文的示例 CSV**

创建 `contacts.sample.csv`（用 UTF-8 保存）：

```csv
Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone
zhang.san@partner.com,张三,三,张,合作伙伴科技,采购部,采购经理,010-12345678,13800000001
li.si@vendor.com,李四,四,李,李四贸易,销售部,销售总监,021-87654321,13900000002
```

- [ ] **Step 4: 写 Pester 骨架并跑通**

创建 `tests/MailContactSync.Tests.ps1`：

```powershell
BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..' 'MailContactSync.psm1'
    Import-Module $modulePath -Force
}

Describe 'Module loads' {
    It 'imports without error' {
        Get-Module MailContactSync | Should -Not -BeNullOrEmpty
    }
}
```

- [ ] **Step 5: 运行测试确认通过**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: PASS（1 个测试通过）。若未装 Pester v5：`Install-Module Pester -MinimumVersion 5.0 -Force -Scope CurrentUser`。

- [ ] **Step 6: Commit**

```bash
git add MailContactSync.psm1 tests/MailContactSync.Tests.ps1 config.sample.psd1 contacts.sample.csv
git commit -m "chore: scaffold mail contact sync project"
```

---

## Task 2: CSV 读取与校验（Import-ContactCsv）

**Files:**
- Modify: `MailContactSync.psm1`
- Test: `tests/MailContactSync.Tests.ps1`

**Interfaces:**
- Produces: `Import-ContactCsv -Path <string>` → 返回哈希表 `@{ Valid = <PSCustomObject[]>; Invalid = <PSCustomObject[]> }`。每个 Valid 项含属性：`Email, DisplayName, FirstName, LastName, Company, Department, Title, Phone, MobilePhone`（`Email` 已小写去空格）。每个 Invalid 项含 `Row`（原始对象）与 `Reason`（字符串）。

> **SUPERSEDED by Task 9:** 实际实现已重命名为 `Import-ContactFile`（按扩展名分派 .csv / .xlsx）；Task 9 末尾给出了完整的新接口与迁移说明。本节保留作为原始设计档案。

- [ ] **Step 1: 写失败测试**

在 `tests/MailContactSync.Tests.ps1` 追加：

```powershell
Describe 'Import-ContactCsv' {
    BeforeAll {
        $tmp = Join-Path $TestDrive 'c.csv'
        $lines = @(
            'Email,DisplayName,FirstName,LastName,Company,Department,Title,Phone,MobilePhone'
            'ZHANG.San@Partner.com , 张三,三,张,合作伙伴科技,采购部,采购经理,010-1,138'
            'bad-email,李四,四,李,公司,部门,职位,021,139'          # 非法邮箱
            ',无邮箱,,,,,,'                                        # 缺 Email
        )
        # 用 UTF-8 (带 BOM) 写入，模拟中文 CSV
        [System.IO.File]::WriteAllLines($tmp, $lines, (New-Object System.Text.UTF8Encoding($true)))
        $script:result = Import-ContactCsv -Path $tmp
    }

    It 'keeps the valid Chinese row' {
        $script:result.Valid.Count | Should -Be 1
        $script:result.Valid[0].DisplayName | Should -Be '张三'
    }
    It 'normalizes email to lowercase and trims' {
        $script:result.Valid[0].Email | Should -Be 'zhang.san@partner.com'
    }
    It 'rejects invalid email and missing email' {
        $script:result.Invalid.Count | Should -Be 2
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: FAIL（`Import-ContactCsv` 未定义）。

- [ ] **Step 3: 实现函数**

在 `MailContactSync.psm1` 追加：

```powershell
function Import-ContactCsv {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "CSV 文件不存在: $Path"
    }
    $rows = Import-Csv -LiteralPath $Path -Encoding UTF8
    $valid = New-Object System.Collections.Generic.List[object]
    $invalid = New-Object System.Collections.Generic.List[object]
    $emailRegex = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

    foreach ($r in $rows) {
        $email = ("$($r.Email)").Trim().ToLowerInvariant()
        $display = ("$($r.DisplayName)").Trim()
        if (-not $email) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = '缺少 Email' }); continue
        }
        if ($email -notmatch $emailRegex) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = "邮箱格式非法: $email" }); continue
        }
        if (-not $display) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = "缺少 DisplayName: $email" }); continue
        }
        $valid.Add([pscustomobject]@{
            Email       = $email
            DisplayName = $display
            FirstName   = ("$($r.FirstName)").Trim()
            LastName    = ("$($r.LastName)").Trim()
            Company     = ("$($r.Company)").Trim()
            Department  = ("$($r.Department)").Trim()
            Title       = ("$($r.Title)").Trim()
            Phone       = ("$($r.Phone)").Trim()
            MobilePhone = ("$($r.MobilePhone)").Trim()
        })
    }
    return @{ Valid = $valid.ToArray(); Invalid = $invalid.ToArray() }
}
```

- [ ] **Step 4: 运行确认通过**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: PASS。

- [ ] **Step 5: Commit**

```bash
git add MailContactSync.psm1 tests/MailContactSync.Tests.ps1
git commit -m "feat: add UTF-8 CSV import with validation"
```

---

## Task 3: 差异比对引擎（Compare-ContactSets）

**Files:**
- Modify: `MailContactSync.psm1`
- Test: `tests/MailContactSync.Tests.ps1`

**Interfaces:**
- Consumes: Task 2 的 Valid 联系人对象作为 `-Desired`。
- Produces: `Compare-ContactSets -Desired <obj[]> -Existing <obj[]>` → 返回对象含 `ToCreate <obj[]>`、`ToUpdate <obj[]>`（每项含 `Desired` 与 `ChangedFields <string[]>`）、`ToDelete <obj[]>`。`-Existing` 项须含 `Email`（小写）及可比对字段（同 Desired 字段名）。比对字段集合：`DisplayName, FirstName, LastName, Company, Department, Title, Phone, MobilePhone`。

- [ ] **Step 1: 写失败测试**

追加：

```powershell
Describe 'Compare-ContactSets' {
    BeforeAll {
        $desired = @(
            [pscustomobject]@{ Email='a@x.com'; DisplayName='新增甲'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' }
            [pscustomobject]@{ Email='b@x.com'; DisplayName='乙改'; FirstName='';LastName='';Company='新公司';Department='';Title='';Phone='';MobilePhone='' }
        )
        $existing = @(
            [pscustomobject]@{ Email='b@x.com'; DisplayName='乙改'; FirstName='';LastName='';Company='旧公司';Department='';Title='';Phone='';MobilePhone='' }
            [pscustomobject]@{ Email='c@x.com'; DisplayName='待删丙'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' }
        )
        $script:diff = Compare-ContactSets -Desired $desired -Existing $existing
    }
    It 'detects create' { $script:diff.ToCreate.Email | Should -Be 'a@x.com' }
    It 'detects delete' { $script:diff.ToDelete.Email | Should -Be 'c@x.com' }
    It 'detects update with changed field' {
        $script:diff.ToUpdate.Count | Should -Be 1
        $script:diff.ToUpdate[0].ChangedFields | Should -Contain 'Company'
    }
    It 'ignores unchanged contact' {
        # b 仅 Company 变；DisplayName 相同不应报为改动
        $script:diff.ToUpdate[0].ChangedFields | Should -Not -Contain 'DisplayName'
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: FAIL（`Compare-ContactSets` 未定义）。

- [ ] **Step 3: 实现函数**

追加：

```powershell
function Compare-ContactSets {
    [CmdletBinding()]
    param(
        [object[]]$Desired = @(),
        [object[]]$Existing = @()
    )
    $fields = 'DisplayName','FirstName','LastName','Company','Department','Title','Phone','MobilePhone'
    $existingMap = @{}
    foreach ($e in $Existing) { $existingMap[$e.Email] = $e }
    $desiredMap = @{}
    foreach ($d in $Desired) { $desiredMap[$d.Email] = $d }

    $toCreate = New-Object System.Collections.Generic.List[object]
    $toUpdate = New-Object System.Collections.Generic.List[object]
    $toDelete = New-Object System.Collections.Generic.List[object]

    foreach ($d in $Desired) {
        if (-not $existingMap.ContainsKey($d.Email)) {
            $toCreate.Add($d)
        } else {
            $ex = $existingMap[$d.Email]
            $changed = New-Object System.Collections.Generic.List[string]
            foreach ($f in $fields) {
                $dv = ("$($d.$f)").Trim()
                $ev = ("$($ex.$f)").Trim()
                if ($dv -ne $ev) { $changed.Add($f) }
            }
            if ($changed.Count -gt 0) {
                $toUpdate.Add([pscustomobject]@{ Desired = $d; ChangedFields = $changed.ToArray() })
            }
        }
    }
    foreach ($e in $Existing) {
        if (-not $desiredMap.ContainsKey($e.Email)) { $toDelete.Add($e) }
    }
    return [pscustomobject]@{
        ToCreate = $toCreate.ToArray()
        ToUpdate = $toUpdate.ToArray()
        ToDelete = $toDelete.ToArray()
    }
}
```

- [ ] **Step 4: 运行确认通过**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: PASS。

- [ ] **Step 5: Commit**

```bash
git add MailContactSync.psm1 tests/MailContactSync.Tests.ps1
git commit -m "feat: add contact diff engine"
```

---

## Task 3.5: DisplayName (coremail) 标签（Add-DisplayNameTag）

**Files:**
- Modify: `MailContactSync.psm1`
- Test: `tests/MailContactSync.Tests.ps1`

**Interfaces:**
- Consumes: Task 2 的 Valid 联系人对象数组（`Email, DisplayName, FirstName, ...`）。
- Produces: `Add-DisplayNameTag -Contacts <obj[]> [-Tag <string>]` → 返回新数组，每个对象的 `DisplayName` 末尾追加 ` (Tag)`。**幂等**：若末尾已有 ` (Tag)`（含半角空格），不再追加。默认 `Tag = '(coremail)'`。返回的对象是新建的 pscustomobject（不修改原对象）。空数组直接返回空数组。

**关键约束（来自 Global Constraints）：**
- 标签在比对与写入之前统一施加，且幂等。否则每次运行都会把 O365 上的 `张三 (coremail)` 与 CSV 的 `张三` 误判为修改。
- Name 字段由 EXO 在创建时跟随 DisplayName（Task 5 实现），本函数只管 DisplayName。

- [ ] **Step 1: 写失败测试**

追加到 `tests/MailContactSync.Tests.ps1` 的 `Describe` 列表末尾：

```powershell
Describe 'Add-DisplayNameTag' {
    BeforeAll {
        $script:contacts = @(
            [pscustomobject]@{ Email='a@x.com'; DisplayName='张三' }
            [pscustomobject]@{ Email='b@x.com'; DisplayName='John Doe' }
            [pscustomobject]@{ Email='c@x.com'; DisplayName='王五 (coremail)' }
            [pscustomobject]@{ Email='d@x.com'; DisplayName='Alice (coremail)' }
        )
        $script:tagged = Add-DisplayNameTag -Contacts $script:contacts
    }
    It 'appends tag to plain Chinese name' {
        ($script:tagged | Where-Object Email -EQ 'a@x.com').DisplayName | Should -Be '张三 (coremail)'
    }
    It 'appends tag to plain English name' {
        ($script:tagged | Where-Object Email -EQ 'b@x.com').DisplayName | Should -Be 'John Doe (coremail)'
    }
    It 'is idempotent: does not double-append Chinese name with tag' {
        ($script:tagged | Where-Object Email -EQ 'c@x.com').DisplayName | Should -Be '王五 (coremail)'
    }
    It 'is idempotent: does not double-append English name with tag' {
        ($script:tagged | Where-Object Email -EQ 'd@x.com').DisplayName | Should -Be 'Alice (coremail)'
    }
    It 'does not mutate the input objects' {
        # 输入对象保持原样（防回归：实现不应就地改写）
        ($script:contacts | Where-Object Email -EQ 'a@x.com').DisplayName | Should -Be '张三'
    }
    It 'preserves the count and email keys' {
        $script:tagged.Count | Should -Be 4
        ($script:tagged.Email -join ',') | Should -Be 'a@x.com,b@x.com,c@x.com,d@x.com'
    }
    It 'handles empty input' {
        Add-DisplayNameTag -Contacts @() | Should -BeNullOrEmpty
    }
    It 'honors a custom tag' {
        $one = @([pscustomobject]@{ Email='e@x.com'; DisplayName='丙' })
        (Add-DisplayNameTag -Contacts $one -Tag '(sync)')[0].DisplayName | Should -Be '丙 (sync)'
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run:
```bash
powershell -NoProfile -Command "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Invoke-Pester -Path ./tests -Output Detailed"
```
Expected: FAIL，`Add-DisplayNameTag` 未定义；已有 Task 2/3 测试仍 PASS。

- [ ] **Step 3: 实现函数**

追加到 `MailContactSync.psm1`：

```powershell
function Add-DisplayNameTag {
    [CmdletBinding()]
    param(
        [object[]]$Contacts = @(),
        [string]$Tag = '(coremail)'
    )
    if (-not $Contacts -or $Contacts.Count -eq 0) { return @() }
    # 默认 Tag 已含括号；只前置空格，不再二次包裹。$Tag='(sync)' -> ' (sync)'
    $suffix = " $Tag"
    $result = New-Object System.Collections.Generic.List[object]
    # Set-StrictMode -Version Latest 下访问不存在的属性会抛错；
    # 测试里 pscustomobject 只有 Email/DisplayName，无 FirstName 等，需用 PSObject.Properties 安全读
    $getProp = {
        param($Obj, $Name)
        $p = $Obj.PSObject.Properties[$Name]
        if ($p) { "$($p.Value)" } else { '' }
    }
    foreach ($c in $Contacts) {
        $name = & $getProp $c 'DisplayName'
        if ($name.EndsWith($suffix, [System.StringComparison]::Ordinal)) {
            $newName = $name
        } else {
            $newName = "$name$suffix"
        }
        $result.Add([pscustomobject]@{
            Email        = (& $getProp $c 'Email').Trim()
            DisplayName  = $newName
            FirstName    = (& $getProp $c 'FirstName').Trim()
            LastName     = (& $getProp $c 'LastName').Trim()
            Company      = (& $getProp $c 'Company').Trim()
            Department   = (& $getProp $c 'Department').Trim()
            Title        = (& $getProp $c 'Title').Trim()
            Phone        = (& $getProp $c 'Phone').Trim()
            MobilePhone  = (& $getProp $c 'MobilePhone').Trim()
        })
    }
    return $result.ToArray()
}
```

- [ ] **Step 4: 运行确认通过**

Run:
```bash
powershell -NoProfile -Command "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Invoke-Pester -Path ./tests -Output Detailed"
```
Expected: 全部 PASS（包含 Task 2/3 的中文断言，无 mojibake）。

- [ ] **Step 5: 验证并强制 UTF-8 BOM**

```bash
head -c3 MailContactSync.psm1 | od -An -tx1     # 应为 ef bb bf
head -c3 tests/MailContactSync.Tests.ps1 | od -An -tx1   # 应为 ef bb bf
```

如缺 BOM，用 PowerShell 重存（5.1 不会把脚本里的中文当 GBK 解）：

```bash
powershell -NoProfile -Command "$p='MailContactSync.psm1'; $t=[IO.File]::ReadAllText($p,[Text.Encoding]::UTF8); [IO.File]::WriteAllText($p,$t,(New-Object Text.UTF8Encoding($true)))"
powershell -NoProfile -Command "$p='tests/MailContactSync.Tests.ps1'; $t=[IO.File]::ReadAllText($p,[Text.Encoding]::UTF8); [IO.File]::WriteAllText($p,$t,(New-Object Text.UTF8Encoding($true)))"
```

- [ ] **Step 6: Commit**

```bash
git add MailContactSync.psm1 tests/MailContactSync.Tests.ps1
git commit -m "feat: add idempotent DisplayName (coremail) tagger"
```

---

## Task 4: HTML 报告生成（Format-SyncReport）

**Files:**
- Modify: `MailContactSync.psm1`
- Test: `tests/MailContactSync.Tests.ps1`

**Interfaces:**
- Consumes: Task 3 的 diff 对象；外加 `Invalid` 数组（Task 2）与时间戳。
- Produces: `Format-SyncReport -Diff <obj> -Invalid <obj[]> -Timestamp <datetime>` → 返回 HTML 字符串。含汇总条（新增/修改/删除/失败 计数），三个配色分区（绿 `#2e7d32` / 橙 `#ef6c00` / 红 `#c62828`），失败区。无变更时给"本次无变更"提示。

- [ ] **Step 1: 写失败测试**

追加：

```powershell
Describe 'Format-SyncReport' {
    It 'renders colored sections and counts' {
        $diff = [pscustomobject]@{
            ToCreate = @([pscustomobject]@{ Email='a@x.com'; DisplayName='新增甲' })
            ToUpdate = @([pscustomobject]@{ Desired=[pscustomobject]@{ Email='b@x.com'; DisplayName='乙' }; ChangedFields=@('Company') })
            ToDelete = @([pscustomobject]@{ Email='c@x.com'; DisplayName='丙' })
        }
        $html = Format-SyncReport -Diff $diff -Invalid @() -Timestamp ([datetime]'2026-07-11T09:00:00')
        $html | Should -Match '新增甲'
        $html | Should -Match '#2e7d32'   # 绿
        $html | Should -Match '#ef6c00'   # 橙
        $html | Should -Match '#c62828'   # 红
        $html | Should -Match 'Company'
    }
    It 'shows no-change notice when empty' {
        $empty = [pscustomobject]@{ ToCreate=@(); ToUpdate=@(); ToDelete=@() }
        $html = Format-SyncReport -Diff $empty -Invalid @() -Timestamp (Get-Date)
        $html | Should -Match '本次无变更'
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: FAIL（`Format-SyncReport` 未定义）。

- [ ] **Step 3: 实现函数**

追加：

```powershell
function Format-SyncReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Diff,
        [object[]]$Invalid = @(),
        [datetime]$Timestamp = (Get-Date)
    )
    function Enc([string]$s) { [System.Web.HttpUtility]::HtmlEncode($s) }
    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    $cCreate = $Diff.ToCreate.Count
    $cUpdate = $Diff.ToUpdate.Count
    $cDelete = $Diff.ToDelete.Count
    $cFail   = $Invalid.Count

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("<html><body style='font-family:Segoe UI,Microsoft YaHei,sans-serif'>")
    [void]$sb.Append("<h2>Office 365 邮件联系人同步报告</h2>")
    [void]$sb.Append("<p>执行时间：$($Timestamp.ToString('yyyy-MM-dd HH:mm:ss'))</p>")
    [void]$sb.Append("<p>汇总：<b style='color:#2e7d32'>新增 $cCreate</b> / <b style='color:#ef6c00'>修改 $cUpdate</b> / <b style='color:#c62828'>删除 $cDelete</b> / <b>失败 $cFail</b></p>")

    if (($cCreate + $cUpdate + $cDelete) -eq 0) {
        [void]$sb.Append("<p><i>本次无变更。</i></p>")
    }

    function Section($title, $color, $rowsHtml) {
        if (-not $rowsHtml) { return '' }
        "<h3 style='color:$color'>$title</h3><table border='1' cellpadding='6' cellspacing='0' style='border-collapse:collapse'>$rowsHtml</table>"
    }

    if ($cCreate) {
        $rows = "<tr><th>DisplayName</th><th>Email</th></tr>"
        foreach ($c in $Diff.ToCreate) { $rows += "<tr><td>$(Enc $c.DisplayName)</td><td>$(Enc $c.Email)</td></tr>" }
        [void]$sb.Append((Section '新增' '#2e7d32' $rows))
    }
    if ($cUpdate) {
        $rows = "<tr><th>DisplayName</th><th>Email</th><th>改动字段</th></tr>"
        foreach ($u in $Diff.ToUpdate) { $rows += "<tr><td>$(Enc $u.Desired.DisplayName)</td><td>$(Enc $u.Desired.Email)</td><td>$(Enc ($u.ChangedFields -join ', '))</td></tr>" }
        [void]$sb.Append((Section '修改' '#ef6c00' $rows))
    }
    if ($cDelete) {
        $rows = "<tr><th>DisplayName</th><th>Email</th></tr>"
        foreach ($c in $Diff.ToDelete) { $rows += "<tr><td>$(Enc $c.DisplayName)</td><td>$(Enc $c.Email)</td></tr>" }
        [void]$sb.Append((Section '删除' '#c62828' $rows))
    }
    if ($cFail) {
        $rows = "<tr><th>原因</th></tr>"
        foreach ($i in $Invalid) { $rows += "<tr><td>$(Enc $i.Reason)</td></tr>" }
        [void]$sb.Append((Section '失败/跳过' '#616161' $rows))
    }
    [void]$sb.Append("</body></html>")
    return $sb.ToString()
}
```

- [ ] **Step 4: 运行确认通过**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: PASS。

- [ ] **Step 5: Commit**

```bash
git add MailContactSync.psm1 tests/MailContactSync.Tests.ps1
git commit -m "feat: add colored HTML sync report"
```

---

## Task 5: Exchange I/O 封装（Get-ManagedContacts / Invoke-ContactChanges）

**Files:**
- Modify: `MailContactSync.psm1`
- Test: `tests/MailContactSync.Tests.ps1`

**Interfaces:**
- Consumes: Task 3 的 diff 对象；`ManagedTag` 字符串。
- Produces:
  - `Get-ManagedContacts -ManagedTag <string>` → 返回带比对字段的对象数组（`Email` 小写）。内部调用 `Get-MailContact`（按 `CustomAttribute2` 过滤）+ `Get-Contact` 取详细字段。
  - `Invoke-ContactChanges -Diff <obj> -ManagedTag <string>` → 执行 New/Set/Remove，逐条 try/catch，返回 `@{ Failed = <obj[]> }`（失败项含 `Reason`）。新建时写 `CustomAttribute2 = $ManagedTag`。

- [ ] **Step 1: 写失败测试（用 Mock 覆盖 Exchange cmdlet）**

追加：

```powershell
Describe 'Invoke-ContactChanges' {
    BeforeAll {
        # EXO cmdlet 在测试环境不存在 → 用 stub 占位（必须在 Mock 之前）
        # stub 必须声明参数块，否则 Pester 无法捕获参数用于 ParameterFilter
        function global:New-MailContact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Name,
                [Parameter()][string]$DisplayName,
                [Parameter()][string]$ExternalEmailAddress,
                [Parameter()][string]$FirstName,
                [Parameter()][string]$LastName
            )
        }
        function global:Set-MailContact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Identity,
                [Parameter()][string]$CustomAttribute2,
                [Parameter()][string]$DisplayName
            )
        }
        function global:Set-Contact {
            [CmdletBinding()]
            param(
                [Parameter()][string]$Identity,
                [Parameter()][string]$FirstName,
                [Parameter()][string]$LastName,
                [Parameter()][string]$Company,
                [Parameter()][string]$Department,
                [Parameter()][string]$Title,
                [Parameter()][string]$Phone,
                [Parameter()][string]$MobilePhone
            )
        }
        function global:Remove-MailContact {
            [CmdletBinding()]
            param([Parameter()][string]$Identity, [switch]$Confirm)
        }
        function global:Get-MailContact {
            [CmdletBinding()]
            param([Parameter()][string]$Filter, [Parameter()][int]$ResultSize)
        }
        function global:Get-Contact {
            [CmdletBinding()]
            param([Parameter()][string]$Identity)
        }
        Mock -ModuleName MailContactSync New-MailContact { }
        Mock -ModuleName MailContactSync Set-MailContact { }
        Mock -ModuleName MailContactSync Set-Contact { }
        Mock -ModuleName MailContactSync Remove-MailContact { }
    }
    It 'calls New/Set/Remove per diff and tags new contacts' {
        $diff = [pscustomobject]@{
            ToCreate = @([pscustomobject]@{ Email='a@x.com'; DisplayName='甲'; FirstName='';LastName='';Company='';Department='';Title='';Phone='';MobilePhone='' })
            ToUpdate = @([pscustomobject]@{ Desired=[pscustomobject]@{ Email='b@x.com'; DisplayName='乙'; FirstName='';LastName='';Company='C';Department='';Title='';Phone='';MobilePhone='' }; ChangedFields=@('Company') })
            ToDelete = @([pscustomobject]@{ Email='c@x.com'; DisplayName='丙' })
        }
        $res = Invoke-ContactChanges -Diff $diff -ManagedTag 'CSVSync'
        Should -Invoke -ModuleName MailContactSync New-MailContact -Times 1
        Should -Invoke -ModuleName MailContactSync Set-MailContact -Times 1 -ParameterFilter { $CustomAttribute2 -eq 'CSVSync' }
        Should -Invoke -ModuleName MailContactSync Remove-MailContact -Times 1
        $res.Failed.Count | Should -Be 0
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: FAIL（函数未定义）。

- [ ] **Step 3: 实现函数**

追加：

```powershell
function Get-ManagedContacts {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ManagedTag)

    $mailContacts = Get-MailContact -ResultSize Unlimited -Filter "CustomAttribute2 -eq '$ManagedTag'"
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($mc in $mailContacts) {
        $c = Get-Contact -Identity $mc.Identity
        $out.Add([pscustomobject]@{
            Email       = ("$($mc.ExternalEmailAddress)" -replace '^SMTP:','').Trim().ToLowerInvariant()
            Identity    = $mc.Identity
            DisplayName = "$($mc.DisplayName)"
            FirstName   = "$($c.FirstName)"
            LastName    = "$($c.LastName)"
            Company     = "$($c.Company)"
            Department  = "$($c.Department)"
            Title       = "$($c.Title)"
            Phone       = "$($c.Phone)"
            MobilePhone = "$($c.MobilePhone)"
        })
    }
    return $out.ToArray()
}

function Invoke-ContactChanges {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Diff,
        [Parameter(Mandatory)][string]$ManagedTag
    )
    $failed = New-Object System.Collections.Generic.List[object]

    foreach ($c in $Diff.ToCreate) {
        try {
            New-MailContact -Name $c.DisplayName -DisplayName $c.DisplayName `
                -ExternalEmailAddress $c.Email -FirstName $c.FirstName -LastName $c.LastName -ErrorAction Stop | Out-Null
            Set-MailContact -Identity $c.Email -CustomAttribute2 $ManagedTag -ErrorAction Stop
            Set-Contact -Identity $c.Email -Company $c.Company -Department $c.Department `
                -Title $c.Title -Phone $c.Phone -MobilePhone $c.MobilePhone -ErrorAction Stop
        } catch {
            $failed.Add([pscustomobject]@{ Email=$c.Email; Reason="新建失败: $($_.Exception.Message)" })
        }
    }
    foreach ($u in $Diff.ToUpdate) {
        $d = $u.Desired
        try {
            Set-MailContact -Identity $d.Email -DisplayName $d.DisplayName -ErrorAction Stop
            Set-Contact -Identity $d.Email -FirstName $d.FirstName -LastName $d.LastName `
                -Company $d.Company -Department $d.Department -Title $d.Title `
                -Phone $d.Phone -MobilePhone $d.MobilePhone -ErrorAction Stop
        } catch {
            $failed.Add([pscustomobject]@{ Email=$d.Email; Reason="更新失败: $($_.Exception.Message)" })
        }
    }
    foreach ($c in $Diff.ToDelete) {
        try {
            Remove-MailContact -Identity $c.Email -Confirm:$false -ErrorAction Stop
        } catch {
            $failed.Add([pscustomobject]@{ Email=$c.Email; Reason="删除失败: $($_.Exception.Message)" })
        }
    }
    return @{ Failed = $failed.ToArray() }
}
```

- [ ] **Step 4: 运行确认通过**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: PASS。

- [ ] **Step 5: Commit**

```bash
git add MailContactSync.psm1 tests/MailContactSync.Tests.ps1
git commit -m "feat: add Exchange apply functions with managed tag"
```

---

## Task 6: SMTP 发送与凭据工具（Send-SyncReport / New-SmtpCredential.ps1）

**Files:**
- Modify: `MailContactSync.psm1`
- Create: `New-SmtpCredential.ps1`
- Test: `tests/MailContactSync.Tests.ps1`

**Interfaces:**
- Consumes: Task 4 的 HTML 字符串 + 配置里的 SMTP 参数。
- Produces: `Send-SyncReport -Config <hashtable> -HtmlBody <string> -Subject <string>` → 用 `Send-MailMessage` 发信，显式 UTF-8 三处编码：`Encoding` / `SubjectEncoding` / `BodyEncoding` 全部 = `[System.Text.Encoding]::UTF8`（PS 5.1 默认后两项是 ASCII，中文会乱码）。凭据文件存在时 `Import-Clixml` 载入 `PSCredential`。

- [ ] **Step 1: 写失败测试（Mock Send-MailMessage）**

追加：

```powershell
Describe 'Send-SyncReport' {
    BeforeAll {
        # Send-MailMessage 是 PS 5.1 内置 cmdlet，但 stub 仍需声明参数块，
        # 否则 Pester ParameterFilter 无法取值（与 Task 5 EXO stub 同根因）
        function global:Send-MailMessage {
            [CmdletBinding()]
            param(
                [Parameter()][string]$SmtpServer,
                [Parameter()][int]$Port,
                [Parameter()][string]$From,
                [Parameter()][string[]]$To,
                [Parameter()][string]$Subject,
                [Parameter()][string]$Body,
                [Parameter()][switch]$BodyAsHtml,
                [Parameter()][System.Text.Encoding]$Encoding,
                [Parameter()][System.Text.Encoding]$SubjectEncoding,
                [Parameter()][System.Text.Encoding]$BodyEncoding,
                [Parameter()][switch]$UseSsl,
                [Parameter()][pscredential]$Credential
            )
        }
        Mock -ModuleName MailContactSync Send-MailMessage { }
    }
    It 'sends UTF-8 mail with configured params' {
        $cfg = @{ SmtpServer='smtp.x.com'; SmtpPort=25; SmtpUseSsl=$false;
                  SmtpFrom='from@x.com'; SmtpTo=@('to@x.com'); SmtpCredentialPath='' }
        Send-SyncReport -Config $cfg -HtmlBody '<html>中文</html>' -Subject '同步报告'
        Should -Invoke -ModuleName MailContactSync Send-MailMessage -Times 1 -ParameterFilter {
            $Encoding -eq ([System.Text.Encoding]::UTF8) -and
            $SubjectEncoding -eq ([System.Text.Encoding]::UTF8) -and
            $BodyEncoding -eq ([System.Text.Encoding]::UTF8) -and
            $BodyAsHtml -eq $true
        }
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: FAIL（`Send-SyncReport` 未定义）。

- [ ] **Step 3: 实现函数**

追加：

```powershell
function Send-SyncReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Config,
        [Parameter(Mandatory)][string]$HtmlBody,
        [Parameter(Mandatory)][string]$Subject
    )
    # 三处编码都显式 UTF8，否则 PS 5.1 默认 SubjectEncoding/BodyEncoding=ASCII 会让中文乱码
    $params = @{
        SmtpServer      = $Config.SmtpServer
        Port            = $Config.SmtpPort
        From            = $Config.SmtpFrom
        To              = $Config.SmtpTo
        Subject         = $Subject
        Body            = $HtmlBody
        BodyAsHtml      = $true
        Encoding        = [System.Text.Encoding]::UTF8
        SubjectEncoding = [System.Text.Encoding]::UTF8
        BodyEncoding    = [System.Text.Encoding]::UTF8
    }
    if ($Config.SmtpUseSsl) { $params.UseSsl = $true }
    if ($Config.SmtpCredentialPath -and (Test-Path -LiteralPath $Config.SmtpCredentialPath)) {
        $params.Credential = Import-Clixml -LiteralPath $Config.SmtpCredentialPath
    }
    Send-MailMessage @params
}
```

- [ ] **Step 4: 运行确认通过**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: PASS。

- [ ] **Step 5: 写凭据生成工具**

创建 `New-SmtpCredential.ps1`：

```powershell
# 交互式生成 DPAPI 加密的 SMTP 凭据文件（仅同一 Windows 账户可解密）。
# 用法：以运行计划任务的服务账户身份执行本脚本。
param([Parameter(Mandatory)][string]$OutPath)
$cred = Get-Credential -Message '输入 SMTP 发件邮箱账号与密码'
$cred | Export-Clixml -LiteralPath $OutPath
Write-Host "已保存加密凭据到: $OutPath" -ForegroundColor Green
```

- [ ] **Step 6: Commit**

```bash
git add MailContactSync.psm1 New-SmtpCredential.ps1 tests/MailContactSync.Tests.ps1
git commit -m "feat: add UTF-8 SMTP report sender and credential tool"
```

---

## Task 7: 主编排脚本（Sync-MailContacts.ps1）

**Files:**
- Create: `Sync-MailContacts.ps1`

**Interfaces:**
- Consumes: 全部模块函数 + `config.psd1`。
- Produces: 可执行入口。流程：设编码 → 读配置 → 连 EXO → 读 CSV → 拉托管联系人 → 应用 DisplayName 标签（CLI 参数覆盖 config） → 比对 → 应用变更 → 写日志 → 发邮件 → 断开。顶层 try/catch 保证异常也尽力发告警邮件。
- CLI 参数：
  - `-ConfigPath <string>` — 配置 psd1 路径，默认脚本同目录 `config.psd1`
  - `-DisplayNameTag <string>` — 覆盖 `config.DisplayNameTag` 的同名标签；用于其他场景切换不同业务标签（默认空串 = 用 config 值）。**取值约束**：必须以 `(` 开头、`)` 结尾（含括号本身），否则报错退出。空串 = 用 config。

- [ ] **Step 1: 写主脚本**

创建 `Sync-MailContacts.ps1`：

```powershell
[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'config.psd1'),
    [string]$DisplayNameTag = ''   # 空串 = 用 config.DisplayNameTag
)

# --- 中文编码：控制台输出 ---
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'MailContactSync.psm1') -Force
$Config = Import-PowerShellDataFile -LiteralPath $ConfigPath

# --- 日志（UTF-8）---
if (-not (Test-Path $Config.LogPath)) { New-Item -ItemType Directory -Path $Config.LogPath -Force | Out-Null }
$logFile = Join-Path $Config.LogPath ("sync-{0:yyyyMMdd-HHmmss}.log" -f (Get-Date))
function Log([string]$m) {
    $line = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $m
    Write-Host $line
    $line | Out-File -LiteralPath $logFile -Append -Encoding UTF8
}

# --- DisplayNameTag：CLI 覆盖 config；校验括号 ---
if ([string]::IsNullOrEmpty($DisplayNameTag)) {
    $tag = [string]$Config.DisplayNameTag
} else {
    $tag = $DisplayNameTag
}
if ($tag.Length -lt 2 -or -not $tag.StartsWith('(') -or -not $tag.EndsWith(')')) {
    throw "DisplayNameTag '$tag' 必须以 '(' 开头、')' 结尾（含括号），例如 '(coremail)' / '(sync)'"
}
Log "DisplayName 标签: $tag"

$connected = $false
try {
    Log "连接 Exchange Online ..."
    Connect-ExchangeOnline -AppId $Config.AppId -CertificateThumbprint $Config.CertificateThumbprint `
        -Organization $Config.Organization -ShowBanner:$false
    $connected = $true

    Log "读取 CSV: $($Config.CsvPath)"
    $csv = Import-ContactCsv -Path $Config.CsvPath
    Log "CSV 有效 $($csv.Valid.Count) 行，无效 $($csv.Invalid.Count) 行"

    Log "应用 DisplayName 标签 '$tag' ..."
    $tagged = Add-DisplayNameTag -Contacts $csv.Valid -Tag $tag

    Log "拉取托管联系人 (CustomAttribute2='$($Config.ManagedTag)') ..."
    $existing = Get-ManagedContacts -ManagedTag $Config.ManagedTag

    $diff = Compare-ContactSets -Desired $tagged -Existing $existing
    Log "比对结果：新增 $($diff.ToCreate.Count) / 修改 $($diff.ToUpdate.Count) / 删除 $($diff.ToDelete.Count)"

    $apply = Invoke-ContactChanges -Diff $diff -ManagedTag $Config.ManagedTag
    $allInvalid = @($csv.Invalid) + @($apply.Failed)
    Log "执行完成，失败/跳过 $($allInvalid.Count) 项"

    $html = Format-SyncReport -Diff $diff -Invalid $allInvalid -Timestamp (Get-Date)
    $subject = "O365联系人同步 [$tag] 新增$($diff.ToCreate.Count)/改$($diff.ToUpdate.Count)/删$($diff.ToDelete.Count)/败$($allInvalid.Count)"
    Send-SyncReport -Config $Config -HtmlBody $html -Subject $subject
    Log "报告邮件已发送"
}
catch {
    $err = $_.Exception.Message
    Log "严重错误: $err"
    try {
        $body = "<html><body><h2 style='color:#c62828'>同步任务失败</h2><pre>$err</pre></body></html>"
        Send-SyncReport -Config $Config -HtmlBody $body -Subject 'O365联系人同步 [失败]'
    } catch { Log "告警邮件发送失败: $($_.Exception.Message)" }
    exit 1
}
finally {
    if ($connected) { Disconnect-ExchangeOnline -Confirm:$false }
}
```

- [ ] **Step 2: 语法与模块加载冒烟测试**

Run: `pwsh -NoProfile -Command "$null = [scriptblock]::Create((Get-Content ./Sync-MailContacts.ps1 -Raw)); Write-Host 'SYNTAX OK'"`
Expected: 输出 `SYNTAX OK`（仅校验语法，不实际连线）。

- [ ] **Step 3: 全量 Pester 回归**

Run: `pwsh -Command "Invoke-Pester ./tests -Output Detailed"`
Expected: 全部 PASS。

- [ ] **Step 4: Commit**

```bash
git add Sync-MailContacts.ps1
git commit -m "feat: add main sync orchestrator with logging and error fallback"
```

---

## Task 8: 部署说明 README

**Files:**
- Create: `README.md`

**Interfaces:**
- Produces: 面向部署者的完整操作手册。

- [ ] **Step 1: 写 README**

创建 `README.md`，须包含以下小节（每节给出可复制命令）：

```markdown
# Office 365 邮件联系人 CSV 同步

## 1. 前置条件
- Windows Server，已装 PowerShell 5.1+
- 安装模块：`Install-Module ExchangeOnlineManagement -Scope AllUsers`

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
复制 `config.sample.psd1` 为 `config.psd1`，填入 AppId、证书指纹、组织域、CSV/日志路径、SMTP 参数。

## 4. SMTP
- 内部中继：填 `SmtpServer`/`SmtpPort`，`SmtpCredentialPath` 留空。
- O365 SMTP AUTH（`smtp.office365.com:587`，`SmtpUseSsl=$true`）：先为发件邮箱开启 SMTP AUTH，再用服务账户执行
  `./New-SmtpCredential.ps1 -OutPath D:\ToolDevelop\Office365Sync\smtp.cred` 生成凭据，路径填入 `SmtpCredentialPath`。

## 5. CSV 格式与中文
- 列：Email, DisplayName, FirstName, LastName, Company, Department, Title, Phone, MobilePhone
- **必须存为 UTF-8**（Excel："另存为" → "CSV UTF-8"）。否则中文乱码。

## 6. 计划任务
- 程序：`powershell.exe`
- 参数：`-NoProfile -ExecutionPolicy Bypass -File "D:\ToolDevelop\Office365Sync\Sync-MailContacts.ps1"`
- 以安装了证书且能解密 SMTP 凭据的**同一服务账户**运行。

## 7. 首次试运行
先用一个只含 1-2 行的 CSV 跑一次，检查 GAL 与收到的报告邮件，确认无误再放全量。

## 8. 安全说明
- 完全镜像同步：CSV 中缺失、但带 `CustomAttribute2=CSVSync` 标记的联系人会被删除。
- 脚本绝不触碰无该标记的联系人。请勿手动给非托管联系人打此标记。
```

- [ ] **Step 2: Commit**

```bash
git add README.md
git commit -m "docs: add deployment README"
```

---

## Task 9: Excel (.xlsx) 支持 + 重命名（SUPERSEDES Task 2 的 Import-ContactCsv）

**Files:**
- Modify: `MailContactSync.psm1`
- Modify: `Sync-MailContacts.ps1`
- Modify: `config.sample.psd1`
- Modify: `tests/MailContactSync.Tests.ps1`
- Modify: `README.md`

**Interfaces (replaces Task 2):**
- Produces: `Import-ContactFile -Path <string>` → 按文件扩展名分派：`.csv` 用 `Import-Csv -Encoding UTF8`；`.xlsx` 用社区标准 `ImportExcel` 模块（Doug Finke）。返回哈希表 `@{ Valid = <PSCustomObject[]>; Invalid = <PSCustomObject[]> }`，与 Task 2 同形。其它扩展抛错。`Email` 已小写去空格；每个 Valid 项含 9 字段；每个 Invalid 项含 `Row` 与 `Reason`。`-Path` 不存在抛 `"源文件不存在: <path>"`。
- XLSX 路径：先用 `Get-Module -ListAvailable ImportExcel` 探测模块，未找到抛 `"未找到 ImportExcel 模块，无法读取 Excel 文件 <path>。请先以管理员 PowerShell 运行: Install-Module ImportExcel -Scope AllUsers"`。
- Config 字段：`config.psd1` 中 `CsvPath` → `SourceFile`，字符串值指向 `.csv` 或 `.xlsx` 文件。

### 决策
| 决策 | 选择 |
|---|---|
| Excel 读取方式 | `ImportExcel` 模块（社区标准；无需安装 Excel/COM） |
| 函数命名 | 单函数 `Import-ContactFile`（按扩展名分派），不是双函数 |
| 后向兼容 | **硬重命名**，无 `CsvPath` / `Import-ContactCsv` 兼容垫片（仓库刚首发，零历史用户负担） |
| ImportExcel 缺失处理 | 抛带安装命令的清晰错误；不自动 Install-Module |
| 测试策略 | `Mock -ModuleName MailContactSync` 拦截 `Import-Excel` / `Import-Module` / `Get-Module`；不依赖 ImportExcel 安装 |
| Commit 风格 | `feat!:` + `BREAKING CHANGE:` footer（semver major） |

### Step 1: 替换测试 `Import-ContactCsv` → `Import-ContactFile`（TDD RED）

在 `tests/MailContactSync.Tests.ps1` 替换 `Describe 'Import-ContactCsv'` 为 `Describe 'Import-ContactFile'`（3 个 Context：CSV 分派 / XLSX 分派 / 不支持的扩展）+ 新增 `Describe 'SourceFile config key (manual smoke)'`。要点：
- 真实 `Import-Csv` 端到端 + Mock `Import-Excel` 验证 `.csv` 路径不调用 ImportExcel
- Mock `Get-Module -ListAvailable ImportExcel` + `Import-Module` + `Import-Excel` 覆盖 `.xlsx` 路径
- `.txt` 抛错 + 不存在文件抛错
- 全部 stub 函数（`Import-Excel` / `Get-Module` / `Import-Module`）必须有 typed `param()` 块，Pester ParameterFilter 才能取值（与 Task 5/6 同根因）
- `Should -Invoke -ModuleName ...` 必须在调用点所在 `It` 块（不在 `BeforeAll`）内执行；Pester v6 BeforeAll/It 跨范围不共享 mock 跟踪

### Step 2: 确认 RED

```powershell
pwsh -NoProfile -Command "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Invoke-Pester -Path ./tests -Output Detailed"
```
预期：`Import-ContactFile` 未定义失败 + `Import-ContactCsv` 不再存在。

### Step 3: 替换模块函数（GREEN）

替换 `MailContactSync.psm1` 4-41 行的 `Import-ContactCsv`：

```powershell
function Import-ContactFile {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "源文件不存在: $Path"
    }

    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    $rows = switch ($ext) {
        '.csv'  { Import-Csv -LiteralPath $Path -Encoding UTF8 }
        '.xlsx' {
            if (-not (Get-Module -ListAvailable ImportExcel)) {
                throw "未找到 ImportExcel 模块，无法读取 Excel 文件 $Path。请先以管理员 PowerShell 运行: Install-Module ImportExcel -Scope AllUsers"
            }
            Import-Module ImportExcel -ErrorAction Stop
            Import-Excel -LiteralPath $Path -WorksheetName $null
        }
        default { throw "不支持的源文件扩展名 '$ext'（仅支持 .csv / .xlsx）: $Path" }
    }

    if ($null -eq $rows) { $rows = @() }

    $valid = New-Object System.Collections.Generic.List[object]
    $invalid = New-Object System.Collections.Generic.List[object]
    $emailRegex = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

    foreach ($r in $rows) {
        $email = ("$($r.Email)").Trim().ToLowerInvariant()
        $display = ("$($r.DisplayName)").Trim()
        if (-not $email) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = '缺少 Email' }); continue
        }
        if ($email -notmatch $emailRegex) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = "邮箱格式非法: $email" }); continue
        }
        if (-not $display) {
            $invalid.Add([pscustomobject]@{ Row = $r; Reason = "缺少 DisplayName: $email" }); continue
        }
        $valid.Add([pscustomobject]@{
            Email       = $email
            DisplayName = $display
            FirstName   = ("$($r.FirstName)").Trim()
            LastName    = ("$($r.LastName)").Trim()
            Company     = ("$($r.Company)").Trim()
            Department  = ("$($r.Department)").Trim()
            Title       = ("$($r.Title)").Trim()
            Phone       = ("$($r.Phone)").Trim()
            MobilePhone = ("$($r.MobilePhone)").Trim()
        })
    }
    return @{ Valid = $valid.ToArray(); Invalid = $invalid.ToArray() }
}
```

### Step 4: 更新 config + 编排 + README + Plan SUPERSEDED 注
- `config.sample.psd1` line 8: `CsvPath` → `SourceFile = '...contacts.csv'   # .csv 或 .xlsx`
- `Sync-MailContacts.ps1` 5 处替换：`Log "读取源文件..."`、函数名、`Log "源文件有效..."`、`$source.Valid` / `$source.Invalid`
- `README.md`：标题加 `（CSV / Excel）`；§1 增加 `Install-Module ImportExcel -Scope AllUsers`；§3 `CSV/日志路径` → `源文件路径`；§5 重写为支持 .csv / .xlsx 的两段；§7 `CSV` → `CSV/XLSX`；§9 `CSV 中缺失` → `源文件中缺失`
- Plan doc Task 2 的 `Produces` 行下增加 `SUPERSEDED by Task 9` 注（指向本节）

### Step 5: 验证

```bash
# Syntax
pwsh -NoProfile -Command "$null = [scriptblock]::Create((Get-Content .\MailContactSync.psm1 -Raw)); $null = [scriptblock]::Create((Get-Content .\Sync-MailContacts.ps1 -Raw)); Write-Host 'SYNTAX OK'"

# Pester regression
pwsh -NoProfile -Command "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Invoke-Pester -Path ./tests -Output Detailed"
# 期望 29/29 PASS

# Config key smoke
pwsh -NoProfile -Command "$c = Import-PowerShellDataFile .\config.sample.psd1; if (-not $c.SourceFile) { throw 'SourceFile missing' }; if ($c.ContainsKey('CsvPath')) { throw 'CsvPath still present' }; Write-Host 'CONFIG OK'"

# BOM (5 files)
for f in MailContactSync.psm1 Sync-MailContacts.ps1 config.sample.psd1 tests/MailContactSync.Tests.ps1 README.md; do head -c3 "$f" | od -An -tx1; done
# 全部应为 ef bb bf
```

### Step 6: Commit

```bash
git add MailContactSync.psm1 Sync-MailContacts.ps1 config.sample.psd1 tests/MailContactSync.Tests.ps1 README.md docs/superpowers/plans/2026-07-11-mailcontact-csv-sync.md .superpowers/sdd/progress.md

git commit -m "$(cat <<'EOF'
feat!: add Excel .xlsx support; rename Import-ContactCsv -> Import-ContactFile and CsvPath -> SourceFile

BREAKING CHANGE: Import-ContactCsv renamed to Import-ContactFile; config field CsvPath renamed to
SourceFile. .xlsx dispatch via ImportExcel module (Doug Finke, community standard). Auto-detects
module availability and throws with install hint if missing. All 21 prior tests still pass; new
tests cover XLSX dispatch (mocked), unsupported extensions, missing files, config key migration.
Co-Authored-By: Claude Opus 4.7 <noreply@anthropic.com>
EOF
)"
```

---

## 自检结果

- **Spec 覆盖：** 认证(Task7)、CSV+编码(Task2/7)、比对(Task3)、镜像删除+标记(Task5)、彩色邮件(Task4)、SMTP+凭据(Task6)、错误处理+日志(Task7)、交付物(Task1/6/8) — 全部有对应任务。
- **占位符：** 无 TBD / 泛化"加错误处理"等；每个代码步骤含完整代码。
- **类型一致：** `Compare-ContactSets` 输出 `ToCreate/ToUpdate/ToDelete` 在 Task4/5/7 一致引用；`ToUpdate` 项的 `Desired`/`ChangedFields` 命名跨任务一致；`Import-ContactCsv`（现 `Import-ContactFile`）的 `Valid/Invalid` 命名一致；`Invoke-ContactChanges` 的 `Failed` 命名一致。
- **Task 9 增量：** 新增 .xlsx 分派支持；硬重命名；`Install-Module ImportExcel` 作为运行 .xlsx 的前置（README §1）。
