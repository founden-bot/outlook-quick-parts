<#
.SYNOPSIS
  Lists the AutoCorrect entries of Word, Excel and classic Outlook, for yourself or for every user of a PC.
.DESCRIPTION
  Office for Windows keeps what it replaces while you type in one file per language, MSO1033.acl for English (United
  States), and has no export. Nothing in that file says which entries a person added, so this script leaves out what
  looks like a spelling correction or a symbol (teh, the) and lists the abbreviations (omw, On my way!). -Everything
  lists all of them. It only reads: Office is not needed or started, no file is changed and nothing is sent anywhere.
  An entry added since Word was opened is in the file once Word and Outlook were closed. Entries kept with formatting are
  not in these files but in Word's Normal.dotm.
.PARAMETER Path
  The .acl files to read. Without it, all of your own.
.PARAMETER AllUsers
  Every user profile on this PC. Run it as an administrator.
.PARAMETER Everything
  Also the spelling corrections and symbols, most of which are Office's own.
.EXAMPLE
  .\Export-AutoCorrectList.ps1 | Export-Csv autocorrect.csv -NoTypeInformation -Encoding UTF8
.EXAMPLE
  .\Export-AutoCorrectList.ps1 -AllUsers | Group-Object User -NoElement
.LINK
  https://slashtype.co/export-word-autocorrect-list
#>
[CmdletBinding(DefaultParameterSetName = 'Mine')]
param(
  [Parameter(ParameterSetName = 'Files', Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
  [Alias('FullName')][string[]]$Path,
  [Parameter(ParameterSetName = 'Everyone', Mandatory)][switch]$AllUsers,
  [switch]$Everything
)

begin {
  Set-StrictMode -Version 2
  $ErrorActionPreference = 'Stop'

  function Get-Letters([string]$Text) { $Text.Normalize([Text.NormalizationForm]::FormD).ToLowerInvariant() -replace '[^\p{L}\p{N}]', '' }

  # How many letters to change, add, drop or swap to get from one to the other.
  function Get-Distance([string]$A, [string]$B) {
    $before = @(); $last = 0..$B.Length
    for ($i = 1; $i -le $A.Length; $i++) {
      $row = New-Object 'int[]' ($B.Length + 1); $row[0] = $i
      for ($j = 1; $j -le $B.Length; $j++) {
        $same = $A[$i - 1] -ceq $B[$j - 1]
        $row[$j] = [Math]::Min([Math]::Min($row[$j - 1] + 1, $last[$j] + 1), $last[$j - 1] + [int](-not $same))
        if ($i -gt 1 -and $j -gt 1 -and $A[$i - 1] -ceq $B[$j - 2] -and $A[$i - 2] -ceq $B[$j - 1]) { $row[$j] = [Math]::Min($row[$j], $before[$j - 2] + 1) }
      }
      $before = $last; $last = $row
    }
    $last[$B.Length]
  }

  # The same rule as https://slashtype.co/export-word-autocorrect-list: a short form of a text, no misspelling put right.
  function Test-Abbreviation([string]$Typed, [string]$Text) {
    if ($Typed -match '\s|^\\') { return $false }
    $short = Get-Letters $Typed; $long = Get-Letters $Text
    if ($long.Length -lt 2 -or (-join ($short.ToCharArray() | Sort-Object)) -ceq (-join ($long.ToCharArray() | Sort-Object))) { return $false }
    if ($Text.Length -gt 60 -or $Text -match '[\r\n]') { return $true }
    # One word in place of another about as long is a spelling put right, however wrong it was.
    if ($Text.Trim() -match '^[\p{L}\p{M}''\u2019-]+$' -and $short.Length -ge 5 -and $short.Length * 10 -ge $long.Length * 7) { return $false }
    $near = if ($short.Length -le 3) { 1 } elseif ($short.Length -le 7) { 2 } else { 3 }
    if ([Math]::Abs($long.Length - $short.Length) -gt $near) { return $true }
    (Get-Distance $short $long) -gt $near
  }

  function Read-List([string]$File, [string]$User) {
    $language = ''
    if ([IO.Path]::GetFileName($File) -match '^MSO(\d+)\.acl$') { try { $language = [Globalization.CultureInfo]::GetCultureInfo([int]$Matches[1]).Name } catch { $language = $Matches[1] } }
    # Office may have it open.
    $stream = New-Object IO.FileStream $File, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]'ReadWrite, Delete')
    try { $bytes = New-Object 'byte[]' $stream.Length; $read = 0; while ($read -lt $bytes.Length) { $n = $stream.Read($bytes, $read, $bytes.Length - $read); if (-not $n) { break }; $read += $n } } finally { $stream.Dispose() }
    # 04 0x 96 00, four bytes, the size of the file, the number of entries, two bytes; then per string a zero, its length, its characters.
    if ($bytes.Length -lt 30 -or $bytes[0] -ne 4 -or $bytes[2] -ne 0x96 -or [BitConverter]::ToUInt32($bytes, 8) -ne $bytes.Length) { Write-Warning "$File is no AutoCorrect list."; return }
    $at = 18
    for ($entry = [BitConverter]::ToUInt32($bytes, 12); $entry -gt 0; $entry--) {
      $pair = foreach ($side in 1, 2) {
        if ($at + 4 -gt $bytes.Length) { Write-Warning "$File ends in the middle of an entry."; return }
        $size = 2 * [BitConverter]::ToUInt16($bytes, $at + 2)
        if ($at + 4 + $size -gt $bytes.Length) { Write-Warning "$File ends in the middle of an entry."; return }
        [Text.Encoding]::Unicode.GetString($bytes, $at + 4, $size); $at += 4 + $size
      }
      if ($Everything -or (Test-Abbreviation $pair[0] $pair[1])) { [pscustomobject]@{ User = $User; Language = $language; Shortcut = $pair[0]; Text = $pair[1] } }
    }
  }

  # MSO0127.acl holds the symbols of Math AutoCorrect.
  function Find-Lists([string]$Roaming) {
    $folder = Join-Path $Roaming 'Microsoft\Office'
    if (Test-Path -LiteralPath $folder) { Get-ChildItem -LiteralPath $folder -Filter 'MSO*.acl' -File | Where-Object { $Everything -or $_.Name -ne 'MSO0127.acl' } | ForEach-Object FullName }
  }
}

process {
  if ($AllUsers) {
    $profiles = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList').ProfilesDirectory
    foreach ($folder in Get-ChildItem -LiteralPath $profiles -Directory) {
      foreach ($file in Find-Lists (Join-Path $folder.FullName 'AppData\Roaming')) { Read-List $file $folder.Name }
    }
  } elseif ($Path) {
    foreach ($file in $Path) { Read-List (Resolve-Path -LiteralPath $file).ProviderPath $env:USERNAME }
  } else {
    $files = @(Find-Lists $env:APPDATA)
    if (-not $files.Count) { Write-Warning "No MSO*.acl in $env:APPDATA\Microsoft\Office: Office has saved no AutoCorrect list for this user." }
    foreach ($file in $files) { Read-List $file $env:USERNAME }
  }
}
