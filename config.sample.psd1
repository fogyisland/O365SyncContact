@{
    # --- Exchange Online 证书 App-only 认证 ---
    AppId              = '00000000-0000-0000-0000-000000000000'
    CertificateThumbprint = 'ABCDEF0123456789ABCDEF0123456789ABCDEF01'
    Organization       = 'contoso.onmicrosoft.com'

    # --- 数据与日志 ---
    SourceFile         = 'D:\ToolDevelop\Office365Sync\contacts.csv'   # .csv 或 .xlsx
    LogPath            = 'D:\ToolDevelop\Office365Sync\logs'
    ManagedTag         = 'CSVSync'   # 写入 CustomAttribute2
    DisplayNameTag     = '(coremail)' # 追加到 DisplayName 末尾，如 张三 (coremail)

    # --- SMTP ---
    SmtpServer         = 'smtp.contoso.com'
    SmtpPort           = 25
    SmtpUseSsl         = $false
    SmtpFrom           = 'o365sync@contoso.com'
    SmtpTo             = @('admin@contoso.com')
    SmtpCredentialPath = ''          # 内部中继留空；O365 SMTP AUTH 填 DPAPI 凭据文件路径
}
