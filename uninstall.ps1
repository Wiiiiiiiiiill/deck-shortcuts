# Deck Shortcuts - removes the add-in from PowerPoint on Windows.
#   $b='https://SITE/'; [Net.ServicePointManager]::SecurityProtocol=3072; iex ((New-Object Net.WebClient).DownloadString($b+'uninstall.ps1'))
# Deletes only what install.ps1 created: its registry value and its folder.
# This file is plain ASCII on purpose.

& {
  $AddinId = 'e2fd8311-8b07-46ea-83e8-91687132b50f'
  $key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
  $dir = Join-Path $env:LOCALAPPDATA 'DeckShortcuts'
  $removed = $false

  if ((Test-Path $key) -and (Get-ItemProperty -Path $key -Name $AddinId -ErrorAction SilentlyContinue)) {
    Remove-ItemProperty -Path $key -Name $AddinId
    $removed = $true
  }
  if (Test-Path $dir) {
    Remove-Item -Path $dir -Recurse -Force
    $removed = $true
  }

  # Office keeps a copy of add-ins it has loaded; clear it so the tab goes away.
  # (Microsoft's documented cache folder; only while no Office app is running.)
  $cache = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
  if (Get-Process POWERPNT, WINWORD, EXCEL -ErrorAction SilentlyContinue) {
    Write-Host 'Close PowerPoint, Word and Excel, then run this again to also clear the Office add-in cache.' -ForegroundColor Yellow
  } elseif (Test-Path $cache) {
    Get-ChildItem -Path $cache -Force | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
  }

  if ($removed) {
    Write-Host 'Deck Shortcuts removed. Close PowerPoint completely and reopen it to finish.' -ForegroundColor Green
  } else {
    Write-Host "Deck Shortcuts isn't installed."
  }
}
