$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$root = Split-Path $PSScriptRoot -Parent
$cfg = Get-Content (Join-Path $root 'config\workstation.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$form = New-Object Windows.Forms.Form
$form.Text = 'Barco Automation - подключение'
$form.Size = New-Object Drawing.Size(570,300)
$form.StartPosition = 'CenterScreen'
$label = New-Object Windows.Forms.Label
$label.SetBounds(18,18,520,105)
$label.Text = "$($cfg.cinema)`r`nAPI: http://$($cfg.bind_ip):8080`r`nАгент: http://$($cfg.bind_ip):8082`r`nПроектор: https://$($cfg.bind_ip):43744/`r`nТокены копируйте только в скрытый запрос на Mac, не в чат."
$form.Controls.Add($label)
$api = New-Object Windows.Forms.Button
$api.Text = 'Скопировать токен API'; $api.SetBounds(18,135,245,35)
$api.Add_Click({ [Windows.Forms.Clipboard]::SetText([Environment]::GetEnvironmentVariable('BARCO_API_TOKEN','User')) })
$form.Controls.Add($api)
$guardian = New-Object Windows.Forms.Button
$guardian.Text = 'Скопировать токен агента'; $guardian.SetBounds(280,135,245,35)
$guardian.Add_Click({ [Windows.Forms.Clipboard]::SetText([Environment]::GetEnvironmentVariable('BARCO_GUARDIAN_TOKEN','User')) })
$form.Controls.Add($guardian)
$status = New-Object Windows.Forms.Button
$status.Text = 'Проверить API (только статус)'; $status.SetBounds(18,185,507,35)
$status.Add_Click({
    try {
        $key = [Environment]::GetEnvironmentVariable('BARCO_API_TOKEN','User')
        $value = Invoke-RestMethod 'http://127.0.0.1:8080/status' -Headers @{'X-API-Key'=$key} -TimeoutSec 5
        $text = if ($value.status -eq 'idle') { 'Готов к командам' } else { $value.status }
        [Windows.Forms.MessageBox]::Show("API: $text. Это не проверка готовности проектора.")
    } catch { [Windows.Forms.MessageBox]::Show('API пока не отвечает. Проверьте launcher.log и agent.log.') }
})
$form.Controls.Add($status)
[void]$form.ShowDialog()
