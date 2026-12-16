$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$root = Split-Path $PSScriptRoot -Parent
$cfg = Get-Content (Join-Path $root 'config\workstation.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$form = New-Object Windows.Forms.Form
$form.Text = 'Barco Automation - подключение'
$form.Size = New-Object Drawing.Size(570,460)
$form.StartPosition = 'CenterScreen'
$label = New-Object Windows.Forms.Label
$label.SetBounds(18,18,520,105)
$label.Text = "$($cfg.cinema)`r`nAPI: http://$($cfg.bind_ip):8080`r`nАгент: http://$($cfg.bind_ip):8082`r`nПроектор: https://$($cfg.bind_ip):43744/`r`nСопряжение v1: создайте код в админке на Mac и введите ниже."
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
$pairLabel = New-Object Windows.Forms.Label
$pairLabel.Text = 'Код сопряжения из админки Mac (не токен API):'; $pairLabel.SetBounds(18,240,507,25)
$form.Controls.Add($pairLabel)
$pairCode = New-Object Windows.Forms.TextBox
$pairCode.SetBounds(18,268,507,28); $pairCode.UseSystemPasswordChar = $true
$form.Controls.Add($pairCode)
$pairButton = New-Object Windows.Forms.Button
$pairButton.Text = 'Сопряжение с Mac'; $pairButton.SetBounds(18,312,507,35)
$pairButton.Add_Click({
    $pairButton.Enabled = $false
    try {
        $current = Get-Content (Join-Path $root 'current.json') -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($current.release_id -notmatch '^[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}$') { throw 'Invalid release' }
        $python = Join-Path $root ('releases\' + $current.release_id + '\runtime\python.exe')
        $result = $pairCode.Text | & $python -B -m barco.pairing.windows --root $root
        if ($LASTEXITCODE -ne 0) { throw 'Код не принят. Проверьте его и создайте новый в админке.' }
        $pairCode.Clear()
        [Windows.Forms.MessageBox]::Show('Код принят. Вернитесь в админку Mac: она автоматически заберёт зашифрованные данные. Это ещё не подтверждение завершения сопряжения. Команды проектору не отправлены.') | Out-Null
    } catch { [Windows.Forms.MessageBox]::Show('Не удалось подготовить сопряжение. Проверьте код и обновление установщика. Токены в чат не отправляйте.') | Out-Null }
    finally { $pairButton.Enabled = $true }
})
$form.Controls.Add($pairButton)
[void]$form.ShowDialog()
