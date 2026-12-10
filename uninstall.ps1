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

  if ($removed) {
    Write-Host 'Deck Shortcuts removed. Close PowerPoint completely and reopen it to finish.' -ForegroundColor Green
  } else {
    Write-Host "Deck Shortcuts isn't installed."
  }
}
