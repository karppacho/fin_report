[CmdletBinding(DefaultParameterSetName='Month')]
param(
    [Parameter(Mandatory, ParameterSetName='Month', Position=0)][string]$Month,
    [Parameter(Mandatory, ParameterSetName='Period')][string]$DateFrom,
    [Parameter(Mandatory, ParameterSetName='Period')][string]$DateTo,
    [Parameter(Mandatory, Position=1)][string]$Directory
)
$ErrorActionPreference = 'Stop'

function Find-ProjectChrome {
    $profile = Join-Path $env:LOCALAPPDATA 'fin_report\chrome-profile'
    $argument = [regex]::Escape("--user-data-dir=$profile")
    $browsers = @(Get-CimInstance Win32_Process -Filter "Name='chrome.exe'" | Where-Object {
        $_.CommandLine -notmatch '(?:^|\s)--type=' -and
        $_.CommandLine -match ('(?:^|\s)(?:"' + $argument + '"|' + $argument + ')(?:\s|$)')
    })
    if (!$browsers.Count) { return }
    if ($browsers.Count -ne 1) { throw 'Найдено несколько процессов Chrome для отчёта.' }
    if ($browsers[0].CommandLine -notmatch '(?:^|\s)--remote-debugging-pipe(?:\s|$)') {
        throw 'Это окно профиля открыто вне программы финансового отчёта.'
    }
    $browsers[0]
}

function Find-ArtifactDirectory($started) {
    $matches = @(Get-ChildItem -LiteralPath $env:TEMP -Directory -Filter 'playwright-artifacts-*' | Where-Object {
        $_.Name -cmatch '^playwright-artifacts-[a-zA-Z0-9]{6}$' -and
        [Math]::Abs(($_.CreationTimeUtc - $started).TotalSeconds) -le 2
    })
    if ($matches.Count -ne 1 -or ($matches[0].Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw 'Не удалось однозначно определить каталог загрузок открытого Chrome.'
    }
    $matches[0].FullName
}

function Get-Matches($root,$property,$value) {
    if (!$root) { return }
    $condition = [System.Windows.Automation.PropertyCondition]::new($property,$value)
    $root.FindAll($desc,$condition)
}

function Find-One($root,$property,$value) {
    $matches = @(Get-Matches $root $property $value)
    if ($matches.Count -gt 1) { throw "В окне 1С неоднозначный элемент «$value»." }
    if ($matches.Count) { $matches[0] }
}

function ById($id) { Find-One $doc $ae::AutomationIdProperty $id }
function ByName($root,$name) { Find-One $root $ae::NameProperty $name }

function Snapshot($root) {
    $cache.Push()
    try { $root.FindAll($desc,$allCondition) } finally { $cache.Pop() }
}

function Form($suffix) {
    $pattern = '^(form\d+)_' + [regex]::Escape($suffix) + '$'
    $matches = @(Snapshot $doc | Where-Object { $_.Cached.AutomationId -cmatch $pattern })
    if ($matches.Count -gt 1) { throw "Видно несколько форм с полем «$suffix»." }
    if ($matches.Count) { $matches[0].Cached.AutomationId.Split('_')[0] }
}

function Wait-For($test,$description,[int]$seconds=12) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    do {
        $value = & $test
        if ($value) { return $value }
        Start-Sleep -Milliseconds 250
    } while ($timer.Elapsed.TotalSeconds -lt $seconds)
    throw "Истекло ожидание в 1С. $description"
}

function Field($id) {
    $node = ById $id
    if (!$node) { throw "Форма не содержит поле «$id»." }
    $node.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value.Trim()
}

function Press($node) {
    if (!$node) { throw 'Не найдена команда 1С.' }
    if ($node.Current.IsOffscreen) {
        $node.GetCurrentPattern([System.Windows.Automation.ScrollItemPattern]::Pattern).ScrollIntoView()
    }
    # Chromium обновляет UIA hit-test асинхронно после прокрутки.
    $timer = [Diagnostics.Stopwatch]::StartNew()
    do {
        $hit = $null
        $r = $node.Current.BoundingRectangle
        if (!$r.IsEmpty -and $r.Width -ge 1 -and $r.Height -ge 1 -and !$node.Current.IsOffscreen) {
            $x = [int]($r.Left + $r.Width / 2)
            $y = [int]($r.Top + $r.Height / 2)
            $p = [ReportInput+Point]::new()
            $p.X=$x
            $p.Y=$y
            $child = [ReportInput]::WindowFromPoint($p)
            if ([ReportInput]::GetForegroundWindow() -eq $handle -and [ReportInput]::GetAncestor($child,2) -eq $handle) {
                $hit = $ae::FromPoint([System.Windows.Point]::new($x,$y))
                while ($hit -and ![System.Windows.Automation.Automation]::Compare($hit,$node)) {
                    $hit = $walker.GetParent($hit)
                }
                if ($hit) { break }
            }
        }
        Start-Sleep -Milliseconds 100
    } while ($timer.Elapsed.TotalSeconds -lt 2)
    if (!$hit -or [ReportInput]::GetForegroundWindow() -ne $handle -or
        [ReportInput]::WindowFromPoint($p) -ne $child -or ![ReportInput]::ScreenToClient($child,[ref]$p)) {
        throw 'Команда 1С перекрыта. Откройте окно финансового отчёта на переднем плане.'
    }
    $position = [IntPtr]($p.Y * 65536 + $p.X)
    foreach ($message in 0x200,0x201,0x202) {
        $button = 0
        if ($message -eq 0x201) { $button = 1 }
        if (![ReportInput]::PostMessage($child,$message,[IntPtr]$button,$position)) {
            throw 'Не удалось нажать команду в окне 1С.'
        }
        Start-Sleep -Milliseconds 35
    }
}

function Header($name) {
    $headers = @(Snapshot $doc | Where-Object { $_.Cached.AutomationId -cmatch '^VW_page\d+headerTopLine_title$' })
    $matches = @($headers | Where-Object { $_.Cached.Name -ceq $name -or (ByName $_ $name) })
    if ($matches.Count -eq 1) { $matches[0].Cached.AutomationId -replace '_title$','' }
}

function Activate-OpenedReport($tab) {
    $item = $walker.GetParent($tab)
    if (!$item -or $item.Current.AutomationId -notmatch '^openedCell_cmd_[0-9a-f-]{36}$') {
        throw 'Не удалось определить команду вкладки отчёта в 1С.'
    }
    $action = $null
    if ($item.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern,[ref]$action)) {
        $action.Invoke()
    } else {
        Press $tab
    }
}

function Open-Report($name,$section,$suffix) {
    if (!(Header $name) -or !(Form $suffix)) {
        $tab = ByName (ById 'openedCell') $name
        if ($tab) { Activate-OpenedReport $tab }
        else {
            $favorite = ByName (ById 'favsCell') $name
            if ($favorite -and !$favorite.Current.IsOffscreen) { Press $favorite }
            else {
                $entry = ByName (ById 'funcPanel') $name
                if (!$entry) {
                    Press (ByName (ById 'themesCell') $section)
                    $entry = Wait-For { ByName (ById 'funcPanel') $name } "Откройте «$name» из раздела «$section»."
                }
                Press $entry
            }
        }
    }
    Wait-For {
        if (Header $name) { Form $suffix }
    } "Ожидалась форма отчёта «$name»."
}

function Check-Filters($prefix,[bool]$cash) {
    if ($cash) {
        $fields = @('Аккаунт','Подразделение','Статус','Группа','Организация','Тип','СпособОплаты','Водитель','Пользователь') |
            ForEach-Object { 'Отбор_' + $_ + '_i0' }
        $fields += 'ФормаКоманднаяПанельСписокСтрокаПоиска_i0'
        $checkbox = 'Отбор_РучнаяКорректировка'
        $chips = ById ($prefix + '_СписокСостояниеПросмотра')
        if ($chips -and @(Snapshot $chips | Where-Object { $_.Current.ClassName -match '\btrainItem\b' }).Count) {
            throw 'В списке кассы установлен дополнительный отбор.'
        }
    } else {
        $fields = 0..2 | ForEach-Object { "КомпоновщикНастроекПользовательскиеНастройкиЭлемент$($_)Значение_i0" }
        $checkbox = 'КомпоновщикНастроекПользовательскиеНастройкиЭлемент3Использование'
    }
    foreach ($key in $fields) {
        $id = $prefix + '_' + $key
        if ((ById $id) -and (Field $id)) { throw 'Очистите поиск и дополнительные отборы в форме 1С.' }
    }
    $box = ById ($prefix + '_' + $checkbox)
    if (!$box -or $box.Current.ClassName -notmatch '\bcheckbox\b' -or $box.Current.ClassName -match '\bselect(?:ed)?\b') {
        throw 'Не удалось подтвердить форму без дополнительного отбора.'
    }
}
function Enter-PickerDate($picker,$suffix,[datetime]$day) {
    $id = $picker + '_' + $suffix + '_i0'
    $node = ById $id
    $expected = $day.ToString('dd.MM.yyyy')
    if ((Field $id) -eq $expected) { return }
    Press $node
    $node.SetFocus()
    $focused = {
        [ReportInput]::GetForegroundWindow() -eq $handle -and
        [System.Windows.Automation.Automation]::Compare($node,$ae::FocusedElement)
    }
    if (!(& $focused)) { throw 'Поле даты календаря не получило фокус.' }
    $rect = $node.Current.BoundingRectangle
    $point = [ReportInput+Point]::new()
    $point.X = [int]($rect.Left+$rect.Width/2)
    $point.Y = [int]($rect.Top+$rect.Height/2)
    $child = [ReportInput]::WindowFromPoint($point)
    if ([ReportInput]::GetAncestor($child,2) -ne $handle) { throw 'Поле календаря перекрыто.' }
    $text = $null
    if ($node.TryGetCurrentPattern([System.Windows.Automation.TextPattern]::Pattern,[ref]$text)) {
        $text.DocumentRange.Select()
    }
    # Home и цифры проходят через маску 1С. Адресуем сообщения только её окну.
    $keys = @(0x24) + @($day.ToString('ddMMyyyy').ToCharArray() | ForEach-Object { [int]$_ }) + @(0x09)
    foreach ($key in $keys) {
        if (!(& $focused)) { throw 'При вводе даты изменилось активное поле календаря.' }
        $scan = [int][ReportInput]::MapVirtualKey($key,0)
        $keyDown = 1 -bor ($scan -shl 16)
        $keyUp = $keyDown -bor ([int]::MinValue) -bor 0x40000000
        if (![ReportInput]::PostMessage($child,0x100,[IntPtr]$key,[IntPtr]$keyDown) -or
            ![ReportInput]::PostMessage($child,0x101,[IntPtr]$key,[IntPtr]$keyUp)) {
            throw 'Не удалось передать дату в календарь 1С.'
        }
        Start-Sleep -Milliseconds 60
    }
    [void](Wait-For { (Field $id) -eq $expected } "Календарь не подтвердил дату $expected." 3)
}

function Select-GridMonth($picker) {
    $panelId = $picker + '_PeriodValue_div'
    $panel = ById $panelId
    if (!$panel -and (ById ($picker + '_SwitchText'))) {
        Press (ById ($picker + '_SwitchText'))
        $timer = [Diagnostics.Stopwatch]::StartNew()
        do {
            $panel = ById $panelId
            if (!$panel) { Start-Sleep -Milliseconds 100 }
        } while (!$panel -and $timer.Elapsed.TotalSeconds -lt 2)
    }
    $labels = @('Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек')
    $year = ''
    $chosen = @()
    $cells = @()
    if ($panel) { $cells = Snapshot $panel }
    foreach ($cell in $cells) {
        $name = $cell.Cached.Name.Trim()
        if ($name -match '^\d{4}$') { $year = $name }
        if ($year -eq $first.Year -and $name -ceq $labels[$first.Month-1]) { $chosen += $cell }
    }
    if ($chosen.Count -gt 1) { throw 'В календаре несколько ячеек выбранного месяца.' }
    if (!$chosen.Count) { return $false }
    Press $chosen[0]
    return $true
}

function Select-Period($trigger) {
    Press $trigger
    $picker = Wait-For { Form 'Select' } 'Ожидалось окно выбора периода.'
    if (!($wholeMonth -and (Select-GridMonth $picker))) {
        $beginId = $picker + '_DateBegin_i0'
        $canEdit = {
            $begin = ById $beginId
            $value = $null
            $begin -and !$begin.Current.IsOffscreen -and
                $begin.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern,[ref]$value) -and
                !$value.Current.IsReadOnly
        }
        if (!(& $canEdit)) {
            Press (ById ($picker + '_SwitchText'))
            [void](Wait-For $canEdit 'Не открылся ввод произвольного периода.')
        }
        Enter-PickerDate $picker 'DateBegin' $first
        Enter-PickerDate $picker 'DateEnd' $last
    }
    [void](Wait-For {
        (Field ($picker + '_DateBegin_i0')) -eq $firstText -and (Field ($picker + '_DateEnd_i0')) -eq $lastText
    } 'Календарь не подтвердил даты.')
    Press (ById ($picker + '_Select'))
    [void](Wait-For { !(ById ($picker + '_Select')) } 'Календарь остался открыт.')
}

function Download($button,$destination) {
    $old = @{}
    foreach ($file in (Get-ChildItem -LiteralPath $artifacts -Force)) { $old[$file.Name] = $true }
    $since = [datetime]::UtcNow
    Press $button
    $source = Wait-For {
        $new = @(Get-ChildItem -LiteralPath $artifacts -File -Force | Where-Object { !$old.ContainsKey($_.Name) })
        $files = @($new | Where-Object { $_.Name -cmatch '^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$' })
        if ($files.Count -gt 1 -or @($new | Where-Object { $_.Name -notmatch '\.crdownload$' }).Count -gt 1) {
            throw 'За время запроса появилось несколько файлов. Повторите сбор.'
        }
        if ($new.Count -ne 1 -or $files.Count -ne 1) { return }
        $file = $files[0]
        if ($file.Attributes -band [IO.FileAttributes]::ReparsePoint -or $file.CreationTimeUtc -lt $since -or $file.LastWriteTimeUtc -lt $since) {
            throw 'Время или тип файла не подтверждает новую загрузку.'
        }
        if ($file.Length -eq 0) { return }
        try { $stream = [IO.File]::Open($file.FullName,'Open','Read','None') } catch [IO.IOException] { return }
        try {
            try { $zip = [IO.Compression.ZipArchive]::new($stream,[IO.Compression.ZipArchiveMode]::Read,$true) }
            catch [IO.InvalidDataException] { return }
            try {
                if (!$zip.GetEntry('xl/workbook.xml') -or !$zip.GetEntry('xl/worksheets/sheet1.xml')) {
                    throw 'Загруженный файл не является книгой Excel.'
                }
                $stream.Position = 0
                $output = [IO.File]::Open($destination,'CreateNew','Write','None')
                try {
                    $ownedDownloads.Add($destination)
                    $stream.CopyTo($output)
                } finally { $output.Dispose() }
            } finally { $zip.Dispose() }
        } finally { $stream.Dispose() }
        $true
    } 'Не получена завершённая новая выгрузка Excel.' 300
}

function Export-Cash($destination) {
    $prefix = Open-Report $cashName 'Банк и касса' 'Отбор_ДатаОперации_i0'
    Check-Filters $prefix $true
    $id = $prefix + '_Отбор_ДатаОперации_i0'
    $endPattern = '\s*[-–—]\s*' + [regex]::Escape($lastText)
    if ($first -eq $last) { $endPattern = '(?:' + $endPattern + ')?' }
    $expected = '^' + [regex]::Escape($firstText) + $endPattern + '$'
    if ((Field $id) -notmatch $expected) { Select-Period (ById ($prefix + '_Отбор_ДатаОперации_CB')) }
    [void](Wait-For { (Field $id) -match $expected } 'Касса не подтвердила период.')
    Press (ById ($prefix + '_ФормаСохранитьВExcel'))
    $dialog = Wait-For { Form 'ФормаОк' } 'Ожидался выбор полей для Excel.'
    [void](Wait-For {
        @(Get-Matches $doc $ae::NameProperty 'Выберите поля к выгрузке' | Where-Object {
            $_.Current.ControlType -eq [System.Windows.Automation.ControlType]::Text
        }).Count -ge 1
    } 'Ожидалась форма «Выберите поля к выгрузке».')
    Download (ById ($dialog + '_ФормаОк')) $destination
}

function Balance-Dates($prefix) {
    $start = Field ($prefix + '_ДатаНачала_i0')
    $end = Field ($prefix + '_ДатаОкончания_i0')
    return ($start -match ('^' + [regex]::Escape($firstText) + '(?:\s+0?0:00:00)?$') -and
            $end -match ('^' + [regex]::Escape($lastText) + '(?:\s+23:59:59)?$'))
}

function Empty-Result($prefix) {
    $result = ById ($prefix + '_Результат')
    if ($result) {
        $cells = @(Snapshot $result | Where-Object { $_.Cached.Name -like 'Отчет не сформирован*' })
        return $cells.Count -eq 1
    }
    return $false
}

function Export-Balance($destination) {
    $prefix = Open-Report $balanceName 'Отчеты' 'ДатаОкончания_i0'
    Check-Filters $prefix $false
    if (!(Empty-Result $prefix)) {
        # Вкладка принадлежит именно выбранному отчёту внутри веб-клиента.
        $tab = ByName (ById 'openedCell') $balanceName
        $parent = $walker.GetParent($tab)
        if ($parent.Current.AutomationId -notmatch '^openedCell_cmd_[0-9a-f-]{36}$') {
            throw 'Не удалось определить вкладку сформированного отчёта.'
        }
        $close = Find-One $parent $ae::AutomationIdProperty ($parent.Current.AutomationId + '_cmd_close')
        Press $close
        [void](Wait-For { !(ByName (ById 'openedCell') $balanceName) } 'Не закрылась вкладка прошлого отчёта.')
        $prefix = Open-Report $balanceName 'Отчеты' 'ДатаОкончания_i0'
    }
    [void](Wait-For { Empty-Result $prefix } 'Ожидалась пустая форма отчёта перед формированием.')
    if (!(Balance-Dates $prefix)) { Select-Period (ById ($prefix + '_ВыбратьПериод')) }
    [void](Wait-For { Balance-Dates $prefix } 'Форма баланса не подтвердила период.')
    Check-Filters $prefix $false
    Press (ById ($prefix + '_ФормаСформировать'))
    [void](Wait-For {
        $result = ById ($prefix + '_Результат')
        if ($result) {
            foreach ($cell in (Snapshot $result)) { if ($cell.Cached.Name -match '^Итого\s+количество\s+ТС\b') { return $true } }
        }
    } 'Не появился итог вновь сформированного баланса.' 240)
    if (!(Balance-Dates $prefix)) { throw 'Изменился период баланса.' }
    Check-Filters $prefix $false
    $header = Header $balanceName
    if (!$header) { throw 'Перед сохранением активен другой отчёт.' }
    Press (ById ($header + '_cmd_SaveButton'))
    $dialog = Wait-For { Form 'FileType_i0' } 'Ожидался выбор формата книги.'
    $id = $dialog + '_FileType_i0'
    $excel = 'Лист\s+Excel\s*2007.*\(\*\.xlsx\)'
    if ((Field $id) -notmatch $excel) {
        Press (ById ($dialog + '_FileType_DLB'))
        $item = Wait-For {
            $items = @(Snapshot $doc | Where-Object { $_.Cached.Name -match $excel -and !$_.Cached.IsOffscreen -and $_.Cached.ControlType -eq [System.Windows.Automation.ControlType]::ListItem })
            if ($items.Count -eq 1) { $items[0] }
        } 'Не найден формат «Лист Excel 2007 (*.xlsx)».'
        Press $item
    }
    [void](Wait-For { (Field $id) -match $excel } 'Не подтвердился формат XLSX.')
    Download (ById ($dialog + '_OK')) $destination
}

$ownedDownloads = [System.Collections.Generic.List[string]]::new()
try {
    $originFile = Join-Path $PSScriptRoot 'one_c_origin.txt'
    $origin = (Get-Content -LiteralPath $originFile -Raw -Encoding UTF8).Trim().TrimEnd('/')
    if ($origin -cnotmatch '^https://[a-zA-Z0-9.-]+(?::[0-9]{1,5})?$') { throw 'Проверьте адрес в one_c_origin.txt.' }
    $publication = 'Alpha'
    $settingsFile = Join-Path $PSScriptRoot 'one_c_local.json'
    if (Test-Path -LiteralPath $settingsFile) {
        $settings = Get-Content -LiteralPath $settingsFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($settings.bases.Alpha) { $publication = $settings.bases.Alpha }
    }
    if ($publication -cnotmatch '^[a-zA-Z0-9_-]+$') { throw 'Проверьте имя публикации Alpha.' }
    $alphaUrl = '^' + [regex]::Escape("$origin/$publication/ru/") + '(?:[?#].*)?$'
    $culture = [cultureinfo]::InvariantCulture
    if ($PSCmdlet.ParameterSetName -eq 'Month') {
        $first = [datetime]::ParseExact($Month+'-01','yyyy-MM-dd',$culture)
        $last = $first.AddDays([datetime]::DaysInMonth($first.Year,$first.Month) - 1)
    } else {
        $first = [datetime]::ParseExact($DateFrom,'yyyy-MM-dd',$culture)
        $last = [datetime]::ParseExact($DateTo,'yyyy-MM-dd',$culture)
        if ($last -lt $first) { throw 'Дата окончания периода раньше даты начала.' }
    }
    $wholeMonth = $first.Day -eq 1 -and $last -eq $first.AddDays([datetime]::DaysInMonth($first.Year,$first.Month) - $first.Day)
    $firstText = $first.ToString('dd.MM.yyyy',$culture)
    $lastText = $last.ToString('dd.MM.yyyy',$culture)
    $browser = Find-ProjectChrome
    if (!$browser) { exit 3 }
    $process = Get-Process -Id $browser.ProcessId
    $artifacts = Find-ArtifactDirectory $process.StartTime.ToUniversalTime()
    $handle = $process.MainWindowHandle
    if (!$handle.ToInt64()) { throw 'У Chrome профиля отчёта нет рабочего окна.' }
    $directoryInfo = Get-Item -LiteralPath $Directory
    if (!$directoryInfo.PSIsContainer -or $directoryInfo.Attributes -band [IO.FileAttributes]::ReparsePoint -or
        @(Get-ChildItem -LiteralPath $directoryInfo.FullName -Force).Count) { throw 'Требуется пустая папка временных выгрузок.' }
    Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes,WindowsBase,System.IO.Compression
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ReportInput {
    [StructLayout(LayoutKind.Sequential)] public struct Point { public int X,Y; }
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr h,int n);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(Point p);
    [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h,uint kind);
    [DllImport("user32.dll")] public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr value);
    [DllImport("user32.dll")] public static extern uint MapVirtualKey(int code,int type);
    [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr w,ref Point pt);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr w,uint msg,IntPtr wp,IntPtr lp);
}
"@
    [void][ReportInput]::SetThreadDpiAwarenessContext([IntPtr]::new(-4))
    if ([ReportInput]::IsIconic($handle)) { [void][ReportInput]::ShowWindowAsync($handle,9) }
    if ([ReportInput]::GetForegroundWindow() -ne $handle) {
        $shell = New-Object -ComObject WScript.Shell
        [void]$shell.AppActivate([int]$browser.ProcessId)
    }
    $ae = [System.Windows.Automation.AutomationElement]
    $desc = [System.Windows.Automation.TreeScope]::Descendants
    $allCondition = [System.Windows.Automation.Condition]::TrueCondition
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $cache = [System.Windows.Automation.CacheRequest]::new()
    $cache.Add($ae::NameProperty)
    $cache.Add($ae::AutomationIdProperty)
    $cache.Add($ae::IsOffscreenProperty)
    $cache.Add($ae::ControlTypeProperty)
    $window = $ae::FromHandle($handle)
    Write-Host 'При запросе входа авторизуйтесь в открытом окне Chrome. Программа ожидает рабочее место 1С до 15 минут.'
    $doc = Wait-For {
        $matched = @(Get-Matches $window $ae::ControlTypeProperty ([System.Windows.Automation.ControlType]::Document) | Where-Object {
            $vp = $null
            $_.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern,[ref]$vp) -and
            $vp.Current.Value -match $alphaUrl -and !$_.Current.IsOffscreen
        })
        if ($matched.Count -eq 1 -and (Find-One $matched[0] $ae::AutomationIdProperty 'themesCell')) { $matched[0] }
    } 'Откройте рабочую вкладку Alpha в окне финансового отчёта.' 900
    $cashName = 'Движение по кассе'
    $balanceName = 'Отчет по разделам баланса по ТС'
    $cashPath = Join-Path $directoryInfo.FullName 'cash.xlsx'
    $balancePath = Join-Path $directoryInfo.FullName 'balances.xlsx'
    Write-Host "Открытый Chrome — выгружаю движения по кассе за $firstText — $lastText."
    Export-Cash $cashPath
    Write-Host "Открытый Chrome — формирую баланс ТС за $firstText — $lastText."
    Export-Balance $balancePath
    exit 0
} catch {
    foreach ($path in $ownedDownloads) {
        if ($path -and [IO.File]::Exists($path)) { [IO.File]::Delete($path) }
    }
    [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
    [Console]::Error.WriteLine($_.Exception.Message)
    [Console]::Error.WriteLine('Можно повторить сбор в открытом окне 1С или передать две готовые выгрузки XLSX через --cash и --balances.')
    exit 1
}
