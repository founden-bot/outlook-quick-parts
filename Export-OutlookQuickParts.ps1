<#
.SYNOPSIS
  Saves the Quick Parts of classic Outlook as a Word document, for yourself or for every user of a PC.
.DESCRIPTION
  Classic Outlook keeps Quick Parts and AutoText in NormalEmail.dotm and has no export. New Outlook takes nothing over from
  that file. This script writes one Word document per user with every part under its name, formatting, pictures, links and
  tables included, ready to be copied into new Outlook. It only reads: the template is not changed, nothing is sent
  anywhere, and neither Outlook nor Word is needed or started. Outlook may stay open; a part added since it was opened is
  in the file once Outlook was closed.
.PARAMETER Path
  Template files to read. Without it, your own NormalEmail.dotm.
.PARAMETER AllUsers
  Every user profile on this PC. Run it as an administrator.
.PARAMETER IncludeWord
  Also Word's own: AutoText in Normal.dotm and Quick Parts in Building Blocks.dotx.
.PARAMETER CountOnly
  Writes no document, only says who has how many parts and when they last changed.
.PARAMETER Destination
  The folder the documents go into. Without it, "Outlook Quick Parts" in your Documents.
.EXAMPLE
  .\Export-OutlookQuickParts.ps1
.EXAMPLE
  .\Export-OutlookQuickParts.ps1 -AllUsers -CountOnly | Export-Csv quick-parts.csv -NoTypeInformation
.EXAMPLE
  .\Export-OutlookQuickParts.ps1 -AllUsers -Destination \\server\share\quick-parts
.LINK
  https://slashtype.co/move-quick-parts-to-new-outlook
#>
[CmdletBinding(DefaultParameterSetName = 'Mine')]
param(
  [Parameter(ParameterSetName = 'Files', Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
  [Alias('FullName')][string[]]$Path,
  [Parameter(ParameterSetName = 'Everyone', Mandatory)][switch]$AllUsers,
  [Parameter(ParameterSetName = 'Mine')][Parameter(ParameterSetName = 'Everyone')][switch]$IncludeWord,
  [switch]$CountOnly,
  [string]$Destination = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Outlook Quick Parts')
)

begin {
  Set-StrictMode -Version 2
  $ErrorActionPreference = 'Stop'
  Add-Type -AssemblyName System.IO.Compression
  $utf8 = New-Object System.Text.UTF8Encoding $false
  $glossary = 'word/glossary/document.xml'
  $relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $package = 'http://schemas.openxmlformats.org/package/2006'
  $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n"
  # What the document takes from the template: how it looks, and what stands in it.
  $taken = '/(?:styles|numbering|fontTable|theme|image|hyperlink|chart|chartStyle|chartColorStyle|chartUserShapes|package|oleObject|diagramData|diagramLayout|diagramQuickStyle|diagramColors|diagramDrawing|footnotes|endnotes|font)$'
  # The galleries a person saves to. Cover pages, headers and the like are Office's own.
  $byPeople = '^(?:docParts|autoTxt|any|default|custQuickParts|custAutoTxt|custom[1-5])$'

  function Get-Value([string]$Tag, [string]$Name) {
    $found = [regex]::Match($Tag, "\s$Name\s*=\s*(?:""([^""]*)""|'([^']*)')")
    if (-not $found.Success) { return '' }
    if ($found.Groups[1].Success) { $found.Groups[1].Value } else { $found.Groups[2].Value }
  }
  function Get-LinksName([string]$Part) { $Part -replace '([^/]+)$', '_rels/$1.rels' }
  function Get-Reached([string]$Source, [string]$Target) {
    $steps = New-Object System.Collections.Generic.List[string]
    if (-not $Target.StartsWith('/')) { $all = $Source.Split('/'); for ($i = 0; $i -lt $all.Length - 1; $i++) { $steps.Add($all[$i]) } }
    foreach ($step in $Target.TrimStart('/').Split('/')) {
      if ($step -eq '..') { if ($steps.Count) { $steps.RemoveAt($steps.Count - 1) } } elseif ($step -and $step -ne '.') { $steps.Add($step) }
    }
    [Uri]::UnescapeDataString($steps -join '/')
  }

  # The way from one part to another: some programs read only this form, not an address that starts at the top.
  function Get-Way([string]$From, [string]$To) {
    $start = $From.Split('/'); $end = $To.Split('/'); $same = 0
    while ($same -lt $start.Length - 1 -and $same -lt $end.Length - 1 -and $start[$same] -ceq $end[$same]) { $same++ }
    ('../' * ($start.Length - 1 - $same)) + ($end[$same..($end.Length - 1)] -join '/')
  }

  <# The parts of one template: how many, and the document they make. #>
  function Read-Template([string]$File, [bool]$WithDocument) {
    # Outlook and Word keep the file open, so others must be let in to write.
    $stream = New-Object System.IO.FileStream $File, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]'ReadWrite, Delete')
    $files = New-Object 'System.Collections.Generic.Dictionary[string,byte[]]'
    try {
      $zip = New-Object System.IO.Compression.ZipArchive $stream, ([IO.Compression.ZipArchiveMode]::Read)
      foreach ($entry in $zip.Entries) {
        if ($entry.FullName -notmatch '^(?:word/|\[Content_Types\])' -or $entry.FullName.EndsWith('/')) { continue }
        if (-not $WithDocument -and $entry.FullName -ne $glossary) { continue }
        $in = $entry.Open(); $memory = New-Object System.IO.MemoryStream
        try { $in.CopyTo($memory) } finally { $in.Dispose() }
        $files[$entry.FullName] = $memory.ToArray()
      }
    } finally { $stream.Dispose() }
    $text = { param($name) if ($files.ContainsKey($name)) { $utf8.GetString($files[$name]).TrimStart([char]0xFEFF) } else { '' } }
    $xml = & $text $glossary
    $root = [regex]::Match($xml, '<w:glossaryDocument\b([^>]*)>')
    $count = 0; $body = New-Object System.Text.StringBuilder
    if ($root.Success) {
      $parts = $xml -split '<w:docPart>'
      for ($i = 1; $i -lt $parts.Length; $i++) {
        $part = $parts[$i]; $about = $part.Substring(0, [Math]::Max(0, $part.IndexOf('</w:docPartPr>')))
        $gallery = Get-Value ([regex]::Match($about, '<w:gallery\b[^>]*>').Value) 'w:val'; if (-not $gallery) { $gallery = 'docParts' }
        if ($gallery -cnotmatch $byPeople -or $about -match '\sw:decorated="(?:1|true)"') { continue }
        $inside = [regex]::Match($part, '(?s)<w:docPartBody>(.*)</w:docPartBody>').Groups[1].Value
        # A page's own settings lead to headers that stay behind, and bookmarks may stand in a document once.
        $inside = [regex]::Replace($inside, '(?s)<w:sectPr\b[^>]*/>|<w:sectPr\b.*?</w:sectPr>|<w:bookmark(?:Start|End)\b[^>]*/>', '')
        if ($inside -cnotmatch '<w:(?:t|drawing|pict|object|sym)[ >]') { continue }
        $count++
        $name = (Get-Value ([regex]::Match($about, '<w:name\b(?:[^>"'']|"[^"]*"|''[^'']*'')*>').Value) 'w:val').Replace('<', '&lt;').Trim()
        if (-not $name) { $name = '-' }
        [void]$body.Append('<w:p><w:pPr><w:keepNext/><w:pBdr><w:top w:val="single" w:sz="4" w:space="6" w:color="BFBFBF"/></w:pBdr><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="595959"/><w:sz w:val="26"/></w:rPr><w:t xml:space="preserve">').Append($name).Append('</w:t></w:r></w:p>').Append($inside)
      }
    }
    if (-not $count -or -not $WithDocument) { return @{ Count = $count; Document = $null } }

    $types = & $text '[Content_Types].xml'
    $typeOf = @{}
    foreach ($tag in [regex]::Matches($types, '<Override\b[^>]*>')) { $typeOf[[Uri]::UnescapeDataString((Get-Value $tag.Value 'PartName').TrimStart('/'))] = Get-Value $tag.Value 'ContentType' }
    $state = @{ Names = @{ $glossary = 'word/document.xml' }; Out = [ordered]@{}; Overrides = New-Object System.Text.StringBuilder }
    $settings = 'word/settings.xml'; $state.Names['our settings'] = $settings
    [void]$state.Overrides.Append('<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>')
    foreach ($first in '[Content_Types].xml', '_rels/.rels', 'word/document.xml') { $state.Out[$first] = $null }
    $state.Out[$settings] = $utf8.GetBytes($head + '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')

    # Takes a part along, under the folder every document has it in, with what it leads to.
    function Add-Part([string]$Part) {
      if ($state.Names.ContainsKey($Part)) { return $state.Names[$Part] }
      $name = $Part -creplace '^word/glossary/', 'word/'
      while ($state.Names.Values -contains $name) { $name = $name -replace '([^/]+)$', 'g_$1' }
      $state.Names[$Part] = $name; $state.Out[$name] = $files[$Part]
      if ($typeOf.ContainsKey($Part)) { [void]$state.Overrides.Append("<Override PartName=""/$name"" ContentType=""$($typeOf[$Part])""/>") }
      Add-Links $Part $name ''
      $name
    }
    function Add-Links([string]$Part, [string]$Name, [string]$More) {
      $kept = ''
      foreach ($tag in [regex]::Matches((& $text (Get-LinksName $Part)), '<Relationship\b[^>]*>')) {
        $type = Get-Value $tag.Value 'Type'
        if ($type -cnotmatch $taken) { continue }
        if ((Get-Value $tag.Value 'TargetMode') -eq 'External') { $kept += $tag.Value -replace '\s*/?>$', '/>'; continue }
        $to = Get-Reached $Part (Get-Value $tag.Value 'Target')
        if ($files.ContainsKey($to)) { $kept += "<Relationship Id=""$(Get-Value $tag.Value 'Id')"" Type=""$type"" Target=""$(Get-Way $Name (Add-Part $to))""/>" }
      }
      if ($kept -or $More) { $state.Out[(Get-LinksName $Name)] = $utf8.GetBytes("$head<Relationships xmlns=""$package/relationships"">$kept$More</Relationships>") }
    }

    # The colours and fonts of the template's theme, where the parts have none of their own.
    $theme = $files.Keys | Where-Object { $_ -match '^word/theme/[^/]+\.xml$' } | Select-Object -First 1
    $more = "<Relationship Id=""slashtypeSettings"" Type=""$relationships/settings"" Target=""settings.xml""/>"
    if ($theme -and (& $text (Get-LinksName $glossary)) -notmatch '/theme"') { $more += "<Relationship Id=""slashtypeTheme"" Type=""$relationships/theme"" Target=""$(Get-Way 'word/document.xml' (Add-Part $theme))""/>" }
    Add-Links $glossary 'word/document.xml' $more
    # Without a page of its own a program may take one of no size: the template's, or a letter with an inch around.
    $main = & $text 'word/document.xml'
    $page = [regex]::Match($main, '<w:pgSz\b[^>]*/>').Value; if (-not $page) { $page = '<w:pgSz w:w="12240" w:h="15840"/>' }
    $around = [regex]::Match($main, '<w:pgMar\b[^>]*/>').Value; if (-not $around) { $around = '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' }
    $state.Out['word/document.xml'] = $utf8.GetBytes("$head<w:document$($root.Groups[1].Value)><w:body>$body<w:p/><w:sectPr>$page$around</w:sectPr></w:body></w:document>")
    $state.Out['_rels/.rels'] = $utf8.GetBytes("$head<Relationships xmlns=""$package/relationships""><Relationship Id=""rId1"" Type=""$relationships/officeDocument"" Target=""word/document.xml""/></Relationships>")
    $kinds = ''
    foreach ($tag in [regex]::Matches($types, '<Default\b[^>]*>')) { if ((Get-Value $tag.Value 'Extension') -notmatch '^(?:rels|xml)$') { $kinds += $tag.Value } }
    $state.Out['[Content_Types].xml'] = $utf8.GetBytes("$head<Types xmlns=""$package/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/>$kinds$($state.Overrides)</Types>")
    $made = New-Object System.IO.MemoryStream
    $zip = New-Object System.IO.Compression.ZipArchive $made, ([IO.Compression.ZipArchiveMode]::Create), $true
    foreach ($name in $state.Out.Keys) { $to = $zip.CreateEntry($name).Open(); try { $to.Write($state.Out[$name], 0, $state.Out[$name].Length) } finally { $to.Dispose() } }
    $zip.Dispose()
    @{ Count = $count; Document = $made.ToArray() }
  }

  function Export-Template([string]$File, [string]$User) {
    $about = Get-Item -LiteralPath $File -Force
    $line = [ordered]@{ User = $User; Source = $about.Name; Parts = 0; LastChanged = $about.LastWriteTime; Document = $null; Problem = $null }
    try {
      $read = Read-Template $about.FullName (-not $CountOnly)
      $line.Parts = $read.Count
      if ($read.Document) {
        $folder = if ($AllUsers) { Join-Path $Destination $User } else { $Destination }
        if (-not (Test-Path -LiteralPath $folder)) { [void](New-Item -ItemType Directory -Path $folder -Force) }
        $folder = (Resolve-Path -LiteralPath $folder).ProviderPath
        $title = if ($about.Name -eq 'NormalEmail.dotm') { 'Outlook Quick Parts' } else { "Quick Parts from $($about.BaseName)" }
        $line.Document = Join-Path $folder "$title.docx"
        [IO.File]::WriteAllBytes($line.Document, $read.Document)
      }
    } catch { $line.Problem = $_.Exception.Message }
    [pscustomobject]$line
  }
  function Find-Templates([string]$Roaming) {
    $found = @(Join-Path $Roaming 'Microsoft\Templates\NormalEmail.dotm')
    if ($IncludeWord) {
      $found += Join-Path $Roaming 'Microsoft\Templates\Normal.dotm'
      $blocks = Join-Path $Roaming 'Microsoft\Document Building Blocks'
      # Office's own "Built-In Building Blocks.dotx" is left out: nobody here wrote it.
      if (Test-Path -LiteralPath $blocks) { $found += Get-ChildItem -LiteralPath $blocks -Recurse -File -Filter '*.dotx' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike 'Built-In*' } | ForEach-Object { $_.FullName } }
    }
    $found | Where-Object { Test-Path -LiteralPath $_ }
  }
}

process {
  if ($AllUsers) {
    $profiles = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList').ProfilesDirectory
    foreach ($folder in Get-ChildItem -LiteralPath $profiles -Directory) {
      foreach ($file in Find-Templates (Join-Path $folder.FullName 'AppData\Roaming')) { Export-Template $file $folder.Name }
    }
  } elseif ($Path) {
    foreach ($file in $Path) { Export-Template (Resolve-Path -LiteralPath $file).ProviderPath $env:USERNAME }
  } else {
    $files = @(Find-Templates $env:APPDATA)
    if (-not $files.Count) { Write-Warning "No NormalEmail.dotm in $env:APPDATA\Microsoft\Templates: classic Outlook has saved no Quick Parts for this user." }
    foreach ($file in $files) { Export-Template $file $env:USERNAME }
  }
}
