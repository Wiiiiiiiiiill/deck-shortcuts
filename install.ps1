# Deck Shortcuts - installer for PowerPoint on Windows.
#
# Run in PowerShell (the add-in's page has the exact line with a Copy button):
#   $b='https://SITE/'; [Net.ServicePointManager]::SecurityProtocol=3072; iex ((New-Object Net.WebClient).DownloadString($b+'install.ps1'))
#
# What it does:
#   1. downloads the add-in manifest from the site and fills in the site address,
#   2. saves it as %LOCALAPPDATA%\DeckShortcuts\deck-shortcuts.xml,
#   3. registers that file for this Windows user only, under
#      HKCU\Software\Microsoft\Office\16.0\WEF\Developer
#      (the same registration Microsoft's add-in developer tools use).
# No admin rights needed. Nothing else changes. Remove it with uninstall.ps1.
# This file is plain ASCII on purpose, so any text decoding runs it correctly.

& {
  $ErrorActionPreference = 'Stop'
  $AddinId = 'e2fd8311-8b07-46ea-83e8-91687132b50f'

  if (-not $b) {
    Write-Host "Copy the full command from the add-in's page: it sets `$b to the site address." -ForegroundColor Yellow
    return
  }
  $base = "$b".Trim()
  if ($base.EndsWith('index.html')) { $base = $base.Substring(0, $base.Length - 10) }
  if (-not $base.EndsWith('/')) { $base += '/' }
  if (-not $base.StartsWith('https://')) {
    Write-Host 'The address must start with https://' -ForegroundColor Yellow
    return
  }

  Write-Host "Installing Deck Shortcuts from $base"
  try {
    $bytes = (New-Object Net.WebClient).DownloadData($base + 'manifest.template.xml')
  } catch {
    Write-Host "Couldn't download $($base)manifest.template.xml : $($_.Exception.Message)" -ForegroundColor Yellow
    return
  }
  $xml = [Text.Encoding]::UTF8.GetString($bytes)
  if ($xml.Length -gt 0 -and $xml[0] -eq [char]0xFEFF) { $xml = $xml.Substring(1) }
  if (-not $xml.Contains('{{BASE_URL}}')) {
    Write-Host "That address doesn't serve the Deck Shortcuts manifest." -ForegroundColor Yellow
    return
  }
  $xml = $xml.Replace('{{BASE_URL}}', $base)

  $dir = Join-Path $env:LOCALAPPDATA 'DeckShortcuts'
  New-Item -ItemType Directory -Force -Path $dir | Out-Null
  $file = Join-Path $dir 'deck-shortcuts.xml'
  [IO.File]::WriteAllText($file, $xml, (New-Object Text.UTF8Encoding($false)))

  # Create the key only if it's missing; never overwrite an existing key.
  $key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
  if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
  New-ItemProperty -Path $key -Name $AddinId -Value $file -PropertyType String -Force | Out-Null

  Write-Host ''
  Write-Host 'Installed.' -ForegroundColor Green
  Write-Host ''
  Write-Host 'Next:'
  if (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
    Write-Host '  1. Close PowerPoint completely and open it again.'
  } else {
    Write-Host '  1. Open PowerPoint.'
  }
  Write-Host "  2. Open a presentation. A 'Shortcuts' tab appears (if not: Home > Add-ins > Deck Shortcuts)."
  Write-Host '  3. Press Ctrl+Alt+Q for the shortcut list.'
  Write-Host ''
  Write-Host 'The keyboard shortcuts need PowerPoint (Microsoft 365) Version 2601 or later: File > Account > About PowerPoint.'
}
