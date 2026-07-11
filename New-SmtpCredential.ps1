# 交互式生成 DPAPI 加密的 SMTP 凭据文件（仅同一 Windows 账户可解密）。
# 用法：以运行计划任务的服务账户身份执行本脚本。
param([Parameter(Mandatory)][string]$OutPath)
$cred = Get-Credential -Message '输入 SMTP 发件邮箱账号与密码'
$cred | Export-Clixml -LiteralPath $OutPath
Write-Host "已保存加密凭据到: $OutPath" -ForegroundColor Green
