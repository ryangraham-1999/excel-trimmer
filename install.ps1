# Installs the trimmer into Excel once (car-coordinator designs/stage-B-trimmer.md section 13).
# Use: irm https://raw.githubusercontent.com/ryangraham-1999/excel-trimmer/main/install.ps1 | iex
# It builds the add-in Trimmer.xlam from the trimmer and price board modules in a hidden Excel of its own (your open
# Excel windows are not touched), saves it in your Excel add-ins folder, switches it on for your Windows user,
# puts Excel's "Trust access to the VBA project object model" setting back as it was and deletes its temp folder.
# Afterwards Ctrl+Shift+T inside Excel trims the open export and Ctrl+Shift+B runs the price board self-test (3 test boards open in Word). Run the line again to update.
# It never saves or changes any of your workbooks and contacts no address but the repo below.
& {
    $base = 'https://raw.githubusercontent.com/ryangraham-1999/excel-trimmer/main/'
    $modules = @('Trimmer.bas', 'TrimmerSelfTest.bas', 'TrimmerTestData.bas', 'TrimmerKeys.bas', 'TrimmerWatch.cls',
        'PriceBoardReader.bas', 'PriceBoardLayout.bas', 'PriceBoardWord.bas', 'PriceBoardFinder.bas', 'PriceBoardNet.bas', 'PriceBoardNetFake.bas', 'PriceBoardCache.bas', 'PriceBoardSort.bas', 'PriceBoardSince.bas', 'PriceBoardMake.bas', 'PriceBoardMenu.bas', 'PriceBoardSelfTest.bas', 'PriceBoardTestData.bas')
    $addInName = 'Trimmer.xlam'
    $ErrorActionPreference = 'Stop'
    function Say([string]$text) { Write-Host ('Trimmer: ' + $text) }
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

    $ver = '16.0'
    $curVer = Get-ItemProperty -Path 'Registry::HKEY_CLASSES_ROOT\Excel.Application\CurVer' -ErrorAction SilentlyContinue
    if ($curVer -and $curVer.'(default)' -match '(\d+)$') { $ver = $Matches[1] + '.0' }
    $userKey = "HKCU:\Software\Microsoft\Office\$ver\Excel\Security"
    foreach ($policyKey in @("HKCU:\Software\Policies\Microsoft\Office\$ver\Excel\Security", "HKLM:\Software\Policies\Microsoft\Office\$ver\Excel\Security")) {
        $policy = Get-ItemProperty -Path $policyKey -Name AccessVBOM -ErrorAction SilentlyContinue
        if ($policy -and $policy.AccessVBOM -eq 0) { Say 'your IT has switched off macro import, so this route cannot work. Use the USB route.'; return }
    }

    $addInFolder = Join-Path $env:APPDATA 'Microsoft\AddIns'
    $target = Join-Path $addInFolder $addInName
    $work = Join-Path $env:TEMP ('excel-trimmer-' + [guid]::NewGuid().ToString('N'))
    $old = Get-ItemProperty -Path $userKey -Name AccessVBOM -ErrorAction SilentlyContinue
    $changed = $false
    $xl = $null
    try {
        New-Item -ItemType Directory -Path $work | Out-Null
        foreach ($m in $modules) {
            $url = $base + $m
            try { Invoke-WebRequest -Uri $url -OutFile (Join-Path $work $m) -UseBasicParsing }
            catch { Say ('could not download ' + $url + ' : ' + $_.Exception.Message); return }
        }

        if (-not (Test-Path $userKey)) { New-Item -Path $userKey -Force | Out-Null }
        $changed = $true
        Set-ItemProperty -Path $userKey -Name AccessVBOM -Value 1 -Type DWord

        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        foreach ($a in @($xl.AddIns)) { if ($a.Name -eq $addInName) { $a.Installed = $false } }
        foreach ($w in @($xl.Workbooks)) { if ($w.Name -eq $addInName) { $w.Close($false) } }

        $wb = $xl.Workbooks.Add()
        try { foreach ($m in $modules) { [void]$wb.VBProject.VBComponents.Import((Join-Path $work $m)) } }
        catch { Say 'Excel refused to load the trimmer code. Close Excel completely, then run the line again.'; return }
        # Report for ryan: which modules are really inside the add-in, which keys have their macro, and a code ID
        # (the same text hash of the downloaded files each time the files are the same). Never stops the install.
        $report = @()
        try {
            $inside = @(); foreach ($c in $wb.VBProject.VBComponents) { $inside += $c.Name }
            foreach ($m in $modules) {
                $n = [IO.Path]::GetFileNameWithoutExtension($m)
                if ($inside -contains $n) { $report += ('  OK      ' + $m) } else { $report += ('  FAILED  ' + $m + ' (not inside the add-in)') }
            }
            $report += ''
            $keyList = @(
                @('Ctrl+Shift+T', 'Trimmer', 'TrimStock', 'trim the open Keyloop export'),
                @('Ctrl+Shift+Y', 'TrimmerSelfTest', 'RunSelfTest', 'trimmer self-test'),
                @('Ctrl+Shift+B', 'PriceBoardSelfTest', 'RunBoardSelfTest', 'price board self-test (3 test boards in Word)'),
                @('Ctrl+Shift+W', 'PriceBoardMake', 'RunMakeBoards', 'make price boards in Word for the selected regs'),
                @('Ctrl+Shift+L', 'PriceBoardMake', 'RunMakeBoardsSinceLast', 'make price boards only for cars new or changed since the last run'),
                @('Ctrl+Shift+P', 'PriceBoardMake', 'RunCheckPrices', 'check website prices against the sheet for the selected regs'))
            foreach ($k in $keyList) {
                $has = $false
                try { $cm = $wb.VBProject.VBComponents.Item($k[1]).CodeModule; $has = ($cm.Lines(1, $cm.CountOfLines) -match ('Sub ' + $k[2] + '\b')) } catch { }
                if ($has) { $report += ('  OK      ' + $k[0] + '  ' + $k[3]) } else { $report += ('  FAILED  ' + $k[0] + '  ' + $k[3] + ' (macro missing)') }
            }
            $ms = New-Object System.IO.MemoryStream
            foreach ($m in $modules) { $b = [IO.File]::ReadAllBytes((Join-Path $work $m)); $ms.Write($b, 0, $b.Length) }
            $sha = [Security.Cryptography.SHA256]::Create()
            $id = ([BitConverter]::ToString($sha.ComputeHash($ms.ToArray())) -replace '-', '').Substring(0, 8).ToLower()
            $report += ''
            $report += ('  Code ID ' + $id + ' (same ID = same code as the coordinator checked)')
        } catch { $report += ('  (could not check the modules: ' + $_.Exception.Message + ')') }
        $wb.Title = 'Excel Trimmer'
        if (-not (Test-Path $addInFolder)) { New-Item -ItemType Directory -Path $addInFolder | Out-Null }
        $wb.SaveAs($target, 55)
        $wb.Close($false)
        # Excel refuses AddIns.Add while no workbook is open ("Unable to get the Add property of the AddIns
        # class"), so a blank workbook stays open for it and is closed again without saving.
        $keep = $xl.Workbooks.Add()
        $added = $xl.AddIns.Add($target, $false)
        $added.Installed = $true
        $isOn = $false
        foreach ($a in @($xl.AddIns)) { if ($a.Name -eq $addInName -and $a.Installed) { $isOn = $true } }
        $keep.Close($false)
        if (-not $isOn) { Say ('the add-in was saved to ' + $target + ' but Excel did not switch it on. Tell the coordinator.'); return }
        Say 'installed. Close every Excel window, open the Keyloop export again, then press Ctrl+Shift+T to trim it (Ctrl+Shift+Y runs the self-test, Ctrl+Shift+B makes 3 test price boards in Word, Ctrl+Shift+W makes price boards in Word for the selected regs, Ctrl+Shift+P checks their website prices against the sheet).'
        Write-Host 'Trimmer: what was installed:'
        foreach ($line in $report) { Write-Host $line }
    }
    catch { Say ('stopped: ' + $_.Exception.Message + ' (' + $_.InvocationInfo.Line.Trim() + ') If the trimmer is already installed, close every Excel window and run the line again.') }
    finally {
        if ($xl) { try { $xl.Quit() } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch { } }
        if ($changed) {
            if ($old) { Set-ItemProperty -Path $userKey -Name AccessVBOM -Value $old.AccessVBOM -Type DWord }
            else { Remove-ItemProperty -Path $userKey -Name AccessVBOM -ErrorAction SilentlyContinue }
        }
        Remove-Item -Path $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}
