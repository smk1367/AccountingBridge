$ErrorActionPreference = 'Stop'
function Find-Python {
    foreach ($candidate in @('py.exe','python.exe','python3.exe')) {
        $cmd = Get-Command $candidate -ErrorAction SilentlyContinue
        if (-not $cmd) { continue }
        try {
            $arguments = if ($candidate -eq 'py.exe') { @('-3','-c','import sys, tkinter; print(sys.executable)') } else { @('-c','import sys, tkinter; print(sys.executable)') }
            $result = & $cmd.Source @arguments 2>$null
            if ($LASTEXITCODE -eq 0 -and $result -and (Test-Path ($result | Select-Object -Last 1))) { return ($result | Select-Object -Last 1) }
        } catch { }
    }
    foreach ($folder in @("$env:LOCALAPPDATA\Programs\Python", "$env:ProgramFiles")) {
        if (-not (Test-Path $folder)) { continue }
        foreach ($p in (Get-ChildItem $folder -Directory -Filter 'Python*' | Sort-Object Name -Descending)) {
            $exe=Join-Path $p.FullName 'python.exe'
            if (Test-Path $exe) {
                try { & $exe -c 'import tkinter' 2>$null; if ($LASTEXITCODE -eq 0) { return $exe } } catch { }
            }
        }
    }
    return $null
}
try {
    $python=Find-Python
    if (-not $python) {
        Write-Host 'Python 3 with Tkinter is required. No third-party Python packages are needed.'
        $answer=Read-Host 'Install Python 3.13 using Windows winget now? (Y/N)'
        if ($answer -notmatch '^[Yy]$') { throw 'Install Python from https://www.python.org/downloads/windows/ (include Tcl/Tk), then run Install.cmd again.' }
        if (-not (Get-Command winget.exe -ErrorAction SilentlyContinue)) { throw 'winget is not available. Install Python from https://www.python.org/downloads/windows/ (include Tcl/Tk), then rerun Install.cmd.' }
        & winget.exe install --id Python.Python.3.13 --exact --scope user --accept-package-agreements --accept-source-agreements
        if ($LASTEXITCODE -ne 0) { throw 'Python installation did not finish. Install Python manually and rerun Install.cmd.' }
        $env:Path=[Environment]::GetEnvironmentVariable('Path','Machine')+';'+[Environment]::GetEnvironmentVariable('Path','User')
        $python=Find-Python
        if (-not $python) { throw 'Close this window and run Install.cmd again after Python installation.' }
    }
    $dest=Join-Path $env:LOCALAPPDATA 'AccountingCoder'
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    Copy-Item (Join-Path $PSScriptRoot 'app.py') (Join-Path $dest 'app.py') -Force
    Copy-Item (Join-Path $PSScriptRoot 'README.txt') (Join-Path $dest 'README.txt') -Force
    $pythonw=Join-Path (Split-Path $python) 'pythonw.exe'
    if (-not (Test-Path $pythonw)) { $pythonw=$python }
    $shell=New-Object -ComObject WScript.Shell
    $desktop=[Environment]::GetFolderPath('Desktop')
    $programs=[Environment]::GetFolderPath('Programs')
    foreach ($folder in @($desktop,$programs)) {
        if (-not (Test-Path $folder)) { continue }
        $link=$shell.CreateShortcut((Join-Path $folder 'Accounting Coder.lnk'))
        $link.TargetPath=$pythonw
        $link.Arguments='"'+(Join-Path $dest 'app.py')+'"'
        $link.WorkingDirectory=$dest
        $link.Description='Sales invoice accounting code mapper'
        $link.Save()
    }
    Write-Host 'Installation successful. Open Accounting Coder from Desktop or Start menu.' -ForegroundColor Green
    Start-Process -FilePath $pythonw -ArgumentList ('"'+(Join-Path $dest 'app.py')+'"')
} catch { Write-Host $_.Exception.Message -ForegroundColor Red; exit 1 }
