param([Parameter(Mandatory=$true)][string]$PayloadRoot, [Parameter(Mandatory=$true)][string]$InstallRoot)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$logDirectory = Join-Path $env:LOCALAPPDATA 'BarcoAutomationSetup'
New-Item -ItemType Directory -Force $logDirectory | Out-Null
Start-Transcript -Path (Join-Path $logDirectory 'setup.log') -Append -Force | Out-Null
$exitCode = 1
$mutex = $null
$ownsMutex = $false
try {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $sid = $identity.User.Value
    $mutex = New-Object Threading.Mutex($false, ('Local\BarcoAutomationSetup-' + $sid))
    $ownsMutex = $mutex.WaitOne(0)
    if (-not $ownsMutex) { throw 'Другой установщик уже работает. Закройте второй экземпляр.' }
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) { throw 'Требуются права администратора под обычной учётной записью кинотеатра.' }
    $sessionId = (Get-Process -Id $PID).SessionId
    $owners = @(Get-CimInstance Win32_Process -Filter "Name='explorer.exe'" | Where-Object { $_.SessionId -eq $sessionId } | ForEach-Object { (Invoke-CimMethod -InputObject $_ -MethodName GetOwnerSid).Sid })
    if ($sid -notin $owners) { throw 'Запустите установщик из рабочего стола обычного пользователя кинотеатра, не от другой учётной записи.' }
    $InstallRoot = [IO.Path]::GetFullPath($InstallRoot).TrimEnd('\')
    if (-not $InstallRoot.StartsWith(($env:USERPROFILE + '\'),[StringComparison]::OrdinalIgnoreCase)) { throw 'Папка установки должна находиться внутри профиля текущего пользователя.' }
    $cursor = $InstallRoot
    while ($cursor.StartsWith(($env:USERPROFILE + '\'),[StringComparison]::OrdinalIgnoreCase)) {
        if ((Test-Path $cursor) -and ((Get-Item -LiteralPath $cursor -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Путь установки не должен проходить через junction/symlink.' }
        $cursor = Split-Path $cursor -Parent
    }
    foreach ($name in @('config','bootstrap','releases','automation_artifacts')) {
        $path = Join-Path $InstallRoot $name
        if ((Test-Path $path) -and ((Get-Item -LiteralPath $path -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Каталоги данных установки не должны быть ссылками.' }
    }
    $python = Join-Path $PayloadRoot 'runtime\python.exe'
    # The embedded runtime never needs py, pip, a global Python or Git on the cinema PC.
    & $python -B -m barco.installer.package verify --payload $PayloadRoot
    if ($LASTEXITCODE -ne 0) { throw 'Проверка целостности пакета не прошла.' }
    & $python -B -c "import fastapi, httpx, uvicorn, selenium, openpyxl, defusedxml, sqlite3; from cryptography.hazmat.primitives.ciphers.aead import AESGCM; import barco.api.server"
    if ($LASTEXITCODE -ne 0) { throw 'Встроенный Python не прошёл проверку зависимостей.' }
    $tailscale = 'C:\Program Files\Tailscale\tailscale.exe'
    if (-not (Test-Path $tailscale)) { throw 'Установите Tailscale с https://tailscale.com/download/windows, войдите в аккаунт и повторите установку.' }
    $bindIp = (& $tailscale ip -4 | Select-Object -First 1).Trim()
    if ($LASTEXITCODE -ne 0 -or -not $bindIp) { throw 'Сначала подключите Tailscale к сети кинотеатров.' }
    $chromePaths = @((Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'), (Join-Path ${env:ProgramFiles(x86)} 'Google\Chrome\Application\chrome.exe'), (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe'))
    if (-not ($chromePaths | Where-Object { Test-Path $_ })) { throw 'Установите Google Chrome с https://www.google.com/chrome/ и повторите установку. Браузер сейчас не запускается.' }
    $cfgPath = Join-Path $InstallRoot 'config\workstation.json'
    $existingCfg = $null
    if (Test-Path $cfgPath) {
        $existingCfg = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($existingCfg.owner_sid -ne $sid) { throw 'Установкой владеет другой Windows-пользователь.' }
    }
    $taskName = 'Barco Guardian'
    $task = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    $bootstrap = Join-Path $InstallRoot 'bootstrap\start_guardian.ps1'
    if ($task -and $task.Actions.Arguments -notlike "*$bootstrap*") { throw 'Обнаружена задача другого checkout. Автоматический перенос старой установки запрещён.' }
    if ($task) { Export-ScheduledTask -TaskName $taskName | Set-Content (Join-Path $logDirectory ('task.backup-' + (Get-Date -Format yyyyMMdd-HHmmssfff) + '.xml')) -Encoding Unicode }
    # No implicit adoption of legacy runtime, journals, tokens or configuration.
    if ((Test-Path $InstallRoot) -and -not (Test-Path (Join-Path $InstallRoot 'bundle_install.json')) -and @(Get-ChildItem $InstallRoot -Force).Count -gt 0) { throw 'Папка не пустая и не принадлежит EXE-установке. Выберите отдельную папку.' }
    $form = New-Object Windows.Forms.Form
    $form.Text = 'Barco Automation — установка / обновление'
    $form.Size = New-Object Drawing.Size(620,470); $form.StartPosition = 'CenterScreen'
    $fields = @{}
    $definitions = @(@('cinema','Название кинотеатра','Козулька'), @('controller_ip','Tailscale IPv4 управляющего Mac','100.120.123.116'), @('projector_ip','Локальный IPv4 проектора','192.168.88.4'))
    $y = 20
    foreach ($definition in $definitions) {
        $caption = New-Object Windows.Forms.Label; $caption.Text = $definition[1]; $caption.SetBounds(18,$y,560,22); $form.Controls.Add($caption)
        $field = New-Object Windows.Forms.TextBox; $field.SetBounds(18,($y+24),560,26)
        $field.Text = if ($existingCfg) { $existingCfg.($definition[0]) } else { $definition[2] }
        if ($existingCfg) { $field.ReadOnly = $true }
        $fields[$definition[0]]=$field; $form.Controls.Add($field); $y += 70
    }
    $pairLabel = New-Object Windows.Forms.Label; $pairLabel.Text = 'Код сопряжения из админки Mac (необязательно)'; $pairLabel.SetBounds(18,235,560,22); $form.Controls.Add($pairLabel)
    $pairCode = New-Object Windows.Forms.TextBox; $pairCode.UseSystemPasswordChar = $true; $pairCode.SetBounds(18,260,560,28); $form.Controls.Add($pairCode)
    $note = New-Object Windows.Forms.Label; $note.SetBounds(18,305,560,45)
    $note.Text = "Компьютер: $bindIp. Обновление сохраняет настройки и журналы. Только свободные службы этой установки могут быть остановлены. Команды проектору не отправляются."
    $form.Controls.Add($note)
    $button = New-Object Windows.Forms.Button; $button.Text = 'Подтверждаю установку / обновление'; $button.SetBounds(18,365,560,36)
    $button.DialogResult = [Windows.Forms.DialogResult]::OK; $form.Controls.Add($button)
    if ($form.ShowDialog() -ne [Windows.Forms.DialogResult]::OK) { throw 'Установка отменена пользователем.' }
    $controllerIp = $fields.controller_ip.Text.Trim(); $projectorIp = $fields.projector_ip.Text.Trim(); $cinema = $fields.cinema.Text.Trim()
    if (-not $cinema -or $cinema.Length -gt 100) { throw 'Укажите название кинотеатра (до 100 символов).' }
    & $python -B -c "import ipaddress,sys; from barco.guardian.agent import tail_ip; tail_ip(sys.argv[1]); tail_ip(sys.argv[2]); a=ipaddress.ip_address(sys.argv[3]); assert a.version==4 and any(a in ipaddress.ip_network(n) for n in ('10.0.0.0/8','172.16.0.0/12','192.168.0.0/16'))" $controllerIp $bindIp $projectorIp
    if ($LASTEXITCODE -ne 0) { throw 'Проверьте адреса Mac, Tailscale и проектора.' }
    if ($existingCfg -and $existingCfg.bind_ip -ne $bindIp) { throw 'Tailscale IP изменился. Нужна отдельная проверка сетевых настроек.' }
    $apiKey = [Environment]::GetEnvironmentVariable('BARCO_API_TOKEN','User')
    $guardianKey = [Environment]::GetEnvironmentVariable('BARCO_GUARDIAN_TOKEN','User')
    $listeners = @(Get-NetTCPConnection -LocalPort 8080,8082 -State Listen -ErrorAction SilentlyContinue)
    if (-not $existingCfg -and ($listeners.Count -gt 0 -or $task)) { throw 'Уже работает другая установка API/агента. Остановите её вручную только после проверки, что она свободна.' }
    if ($existingCfg -and (Test-Path (Join-Path $InstallRoot 'current.json'))) {
        $markerPath = Join-Path $InstallRoot 'automation_artifacts\api_recovery.json'
        if ((Test-Path $markerPath) -and (Get-Content $markerPath -Raw | ConvertFrom-Json).status -eq 'active') { throw 'Осталось активное/прерванное задание. Обновление заблокировано до ручной проверки.' }
        $timerPath = Join-Path $InstallRoot 'automation_artifacts\scheduler_timer.json'
        if ((Test-Path $timerPath) -and (Get-Content $timerPath -Raw | ConvertFrom-Json).status -in @('preparing','waiting','resuming')) { throw 'Активен таймер. Обновление запрещено.' }
        $current = Get-Content (Join-Path $InstallRoot 'current.json') -Raw | ConvertFrom-Json
        if ($current.release_id -notmatch '^[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}$') { throw 'Некорректный указатель версии.' }
        $oldPython = Join-Path $InstallRoot ('releases\' + $current.release_id + '\runtime\python.exe')
        $processes = @(Get-CimInstance Win32_Process | Where-Object { $_.ExecutablePath -and $_.ExecutablePath.StartsWith(($InstallRoot + '\releases\'),[StringComparison]::OrdinalIgnoreCase) })
        foreach ($process in $processes) {
            if ($process.ExecutablePath -ne $oldPython -or ($process.CommandLine -notmatch '-m barco\.(guardian\.agent|api\.server)' -and $process.CommandLine -notmatch '-m uvicorn barco\.api\.server:app')) { throw 'Обнаружен неподтверждённый процесс установки. Обновление запрещено.' }
        }
        foreach ($listener in $listeners) {
            if ($listener.OwningProcess -notin $processes.ProcessId) { throw 'Порт занят процессом не этой установки.' }
        }
        if ($listeners | Where-Object { $_.LocalPort -eq 8080 }) {
            if (-not $apiKey -or -not $guardianKey) { throw 'Для безопасного обновления нужны существующие токены.' }
            $drain = Invoke-RestMethod 'http://127.0.0.1:8080/maintenance/drain-for-update' -Method Post -Headers @{'X-Guardian-Key'=$guardianKey} -TimeoutSec 5
            if ($drain.status -ne 'draining') { throw 'API не подтвердил свободное состояние.' }
        } elseif ($processes | Where-Object { $_.CommandLine -match 'uvicorn' }) { throw 'Живой API не отвечает. Принудительное обновление запрещено.' }
        if ($task) { Stop-ScheduledTask -TaskName $taskName }
        foreach ($process in $processes) {
            $live = Get-CimInstance Win32_Process -Filter "ProcessId=$($process.ProcessId)"
            if ($live -and $live.ExecutablePath -eq $process.ExecutablePath -and $live.CreationDate -eq $process.CreationDate) { Stop-Process -Id $process.ProcessId -ErrorAction Stop }
        }
        if (Get-NetTCPConnection -LocalPort 8080,8082 -State Listen -ErrorAction SilentlyContinue) { throw 'Порты ещё заняты. Повторных остановок не выполняем.' }
    }
    & $python -B -m barco.installer.package stage --payload $PayloadRoot --root $InstallRoot
    if ($LASTEXITCODE -ne 0) { throw 'Не удалось подготовить версию. Предыдущий указатель версии не менялся.' }
    $manifest = Get-Content (Join-Path $PayloadRoot 'manifest.json') -Raw | ConvertFrom-Json
    $configDirectory = Join-Path $InstallRoot 'config'; New-Item -ItemType Directory -Force $configDirectory | Out-Null
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmssfff'
    if ($existingCfg) { Copy-Item $cfgPath ($cfgPath + ".backup-$stamp") }
    else {
        $cfg = @{schema=1;cinema=$cinema;controller_ip=$controllerIp;projector_ip=$projectorIp;bind_ip=$bindIp;owner_sid=$sid}
        [IO.File]::WriteAllText($cfgPath,($cfg|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
    }
    foreach ($name in @('BARCO_API_TOKEN','BARCO_GUARDIAN_TOKEN')) {
        $value = [Environment]::GetEnvironmentVariable($name,'User')
        if (-not $value) {
            $value = & $python -B -c 'import secrets; print(secrets.token_hex(32))'
            if ($LASTEXITCODE -ne 0 -or $value -notmatch '^[0-9a-f]{64}$') { throw 'Не удалось создать токен.' }
            [Environment]::SetEnvironmentVariable($name,$value.Trim(),'User')
        }
    }
    $apiKey=[Environment]::GetEnvironmentVariable('BARCO_API_TOKEN','User'); $guardianKey=[Environment]::GetEnvironmentVariable('BARCO_GUARDIAN_TOKEN','User')
    if ($apiKey.Length -lt 32 -or $guardianKey -notmatch '^[0-9a-f]{64}$' -or $apiKey -ceq $guardianKey) { throw 'Некорректные или совпадающие токены. Существующие секреты не заменены.' }
    $guardianConfig = Join-Path $configDirectory 'guardian_config.json'
    if (-not (Test-Path $guardianConfig)) {
        [IO.File]::WriteAllText($guardianConfig,(@{enabled=$true;bind_host=$bindIp;controller_ips=@($controllerIp)}|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
    }
    $env:BARCO_DATA_ROOT = $InstallRoot
    & (Join-Path $PayloadRoot 'scripts\windows\configure_projector_proxy.ps1') -ControllerIp $controllerIp -ProjectorIp $projectorIp -Confirmed
    foreach ($port in @(8080,8082)) {
        $rule = "BarcoManaged-$port-Tailscale"
        if (Get-NetFirewallRule -Name $rule -ErrorAction SilentlyContinue) {
            Set-NetFirewallRule -Name $rule -Enabled True -Action Allow -Profile Any
            Get-NetFirewallRule -Name $rule | Get-NetFirewallAddressFilter | Set-NetFirewallAddressFilter -LocalAddress $bindIp -RemoteAddress $controllerIp
        } else {
            New-NetFirewallRule -Name $rule -DisplayName "Barco managed port $port via Tailscale" -Direction Inbound -Action Allow -Protocol TCP -LocalPort $port -LocalAddress $bindIp -RemoteAddress $controllerIp -Profile Any | Out-Null
        }
    }
    $bootstrapDirectory = Join-Path $InstallRoot 'bootstrap'; New-Item -ItemType Directory -Force $bootstrapDirectory | Out-Null
    Copy-Item (Join-Path $PayloadRoot 'setup\start_packaged_guardian.ps1') $bootstrap -Force
    Copy-Item (Join-Path $PayloadRoot 'setup\connection.ps1') (Join-Path $bootstrapDirectory 'connection.ps1') -Force
    & icacls.exe $InstallRoot /grant ("*" + $sid + ':(OI)(CI)M') /T | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'Не удалось настроить доступ пользователя к runtime.' }
    $shell = New-Object -ComObject WScript.Shell
    $menu = Join-Path ([Environment]::GetFolderPath('Programs')) 'Barco Automation'; New-Item -ItemType Directory -Force $menu | Out-Null
    $shortcut = $shell.CreateShortcut((Join-Path $menu 'Подключение и статус.lnk'))
    $shortcut.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    $shortcut.Arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $bootstrapDirectory + '\connection.ps1"'; $shortcut.Save()
    $shortcut = $shell.CreateShortcut((Join-Path $menu 'Папка установки.lnk')); $shortcut.TargetPath=$InstallRoot; $shortcut.Save()
    $action = New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument ('-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $bootstrap + '"') -WorkingDirectory $InstallRoot
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $sid
    $settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    $taskPrincipal = New-ScheduledTaskPrincipal -UserId $sid -LogonType Interactive -RunLevel Limited
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $taskPrincipal -Force | Out-Null
    & $python -B -m barco.installer.package activate --root $InstallRoot --release-id $manifest.release_id
    if ($LASTEXITCODE -ne 0) { throw 'Не удалось активировать версию.' }
    Start-ScheduledTask -TaskName $taskName
    if ($pairCode.Text.Trim()) {
        $pairResult = $pairCode.Text | & (Join-Path $InstallRoot ('releases\' + $manifest.release_id + '\runtime\python.exe')) -B -m barco.pairing.windows --root $InstallRoot
        if ($LASTEXITCODE -ne 0) { [Windows.Forms.MessageBox]::Show('Установка готова, но код сопряжения не принят. Создайте новый код на Mac и введите в окне «Подключение и статус».') | Out-Null }
        $pairCode.Clear()
    }
    New-Item 'HKCU:\Software\BarcoAutomation' -Force | Out-Null
    New-ItemProperty 'HKCU:\Software\BarcoAutomation' -Name InstallRoot -Value $InstallRoot -PropertyType String -Force | Out-Null
    $exitCode=0
    [Windows.Forms.MessageBox]::Show("Установка завершена. Агент запущен задачей Barco Guardian. API обычно появляется в течение минуты. Меню Пуск → Barco Automation → Подключение и статус. Команды проектору не отправлялись.") | Out-Null
} catch {
    Write-Host "SETUP FAILED: $($_.Exception.Message)"
    [Windows.Forms.MessageBox]::Show("Установка не завершена: $($_.Exception.Message)`r`nЖурнал: $logDirectory\setup.log`r`nДанные и журналы не удалялись. Не повторяйте команды проектору.") | Out-Null
} finally {
    if ($ownsMutex) { $mutex.ReleaseMutex() }
    if ($mutex) { $mutex.Dispose() }
    Stop-Transcript | Out-Null
}
exit $exitCode
