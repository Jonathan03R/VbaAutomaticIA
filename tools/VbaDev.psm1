Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$script:DefaultVbaPassword = ',}vkq6V\@X2C+8YGp?{+s'
$script:Utf8 = New-Object Text.UTF8Encoding($false, $true)
$script:Ansi = [Text.Encoding]::GetEncoding(
    [Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage,
    (New-Object Text.EncoderExceptionFallback), (New-Object Text.DecoderExceptionFallback))
$script:CustomUiParts = @('customUI/customUI.xml', 'customUI/customUI14.xml')
. (Join-Path $PSScriptRoot 'VbaWorkbookIntegrity.ps1')

function Acquire-VbaSessionLock([string] $MetaDirectory, [ValidateSet('dev', 'ui')] [string] $Mode) {
    New-Item -ItemType Directory -Path $MetaDirectory -Force | Out-Null
    $path = Join-Path $MetaDirectory 'session.lock'
    for ($attempt = 0; $attempt -lt 2; $attempt++) {
        try {
            $stream = [IO.File]::Open($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
            try {
                $payload = @{ Pid = $PID; Mode = $Mode } | ConvertTo-Json -Compress
                $bytes = [Text.Encoding]::UTF8.GetBytes($payload)
                $stream.Write($bytes, 0, $bytes.Length)
                $stream.Flush()
            } finally { $stream.Dispose() }
            return @{ Path = $path }
        } catch [IO.IOException] {
            $active = 'otro proceso'
            $activePid = $null
            try {
                $state = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json
                $active = 'vba ' + $state.Mode
                $activePid = [int]$state.Pid
            } catch {}
            if ($activePid) {
                try { Get-Process -Id $activePid -ErrorAction Stop | Out-Null }
                catch {
                    Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
                    continue
                }
            }
            throw "No se puede iniciar vba $Mode porque $active ya está ejecutándose en este proyecto. Deténlo con Ctrl+C."
        }
    }
    throw "No se pudo crear bloqueo para vba $Mode."
}

function Release-VbaSessionLock($Lock) {
    if (-not $Lock) { return }
    if ($Lock.Path) { Remove-Item -LiteralPath $Lock.Path -Force -ErrorAction SilentlyContinue }
}

function Assert-CustomUiWorkbook([string] $Workbook) {
    if ([IO.Path]::GetExtension($Workbook) -ine '.xlsm') { throw 'Custom UI solo admite libros .xlsm.' }
    if (-not (Test-Path -LiteralPath $Workbook -PathType Leaf)) { throw "No existe libro Excel: $Workbook" }
}

function Import-CustomUiAssemblies {
    Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
}

function Read-ZipEntryText($Archive, [string] $Name) {
    $entry = $Archive.GetEntry($Name)
    if (-not $entry) { return $null }
    $input = $entry.Open()
    try {
        $reader = New-Object IO.StreamReader($input, [Text.Encoding]::UTF8, $true)
        try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $input.Dispose() }
}

function Write-ZipEntryText($Archive, [string] $Name, [string] $Value) {
    $previous = $Archive.GetEntry($Name)
    if ($previous) { $previous.Delete() }
    $entry = $Archive.CreateEntry($Name)
    $output = $entry.Open()
    try {
        $bytes = $script:Utf8.GetBytes($Value)
        $output.Write($bytes, 0, $bytes.Length)
    } finally { $output.Dispose() }
}

function Register-CustomUiPart($Archive, [string] $Part) {
    $relationshipName = '_rels/.rels'
    $relationshipType = if ($Part -eq 'customUI/customUI14.xml') {
        'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility'
    } else {
        'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility'
    }
    $relationshipsNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $relationshipsText = Read-ZipEntryText $Archive $relationshipName
    if (-not $relationshipsText) { throw 'El libro no contiene _rels/.rels.' }
    [xml]$relationships = $relationshipsText
    $relationship = @($relationships.DocumentElement.ChildNodes | Where-Object {
        $_.LocalName -eq 'Relationship' -and $_.GetAttribute('Target').TrimStart('/') -eq $Part
    }) | Select-Object -First 1
    if (-not $relationship) {
        $usedIds = @($relationships.DocumentElement.ChildNodes | ForEach-Object { $_.GetAttribute('Id') })
        $index = 1
        do { $id = 'rIdCustomUI' + $index; $index++ } while ($usedIds -contains $id)
        $relationship = $relationships.CreateElement('Relationship', $relationshipsNs)
        $relationship.SetAttribute('Id', $id)
        $relationship.SetAttribute('Type', $relationshipType)
        $relationship.SetAttribute('Target', $Part)
        $null = $relationships.DocumentElement.AppendChild($relationship)
        Write-ZipEntryText $Archive $relationshipName $relationships.OuterXml
    } elseif ($relationship.GetAttribute('Type') -ne $relationshipType) {
        $relationship.SetAttribute('Type', $relationshipType)
        Write-ZipEntryText $Archive $relationshipName $relationships.OuterXml
    }

    $contentTypesName = '[Content_Types].xml'
    $contentTypesNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
    $contentTypesText = Read-ZipEntryText $Archive $contentTypesName
    if (-not $contentTypesText) { throw 'El libro no contiene [Content_Types].xml.' }
    [xml]$contentTypes = $contentTypesText
    $partName = '/' + $Part
    $override = @($contentTypes.DocumentElement.ChildNodes | Where-Object {
        $_.LocalName -eq 'Override' -and $_.GetAttribute('PartName') -eq $partName
    }) | Select-Object -First 1
    if (-not $override) {
        $override = $contentTypes.CreateElement('Override', $contentTypesNs)
        $override.SetAttribute('PartName', $partName)
        $override.SetAttribute('ContentType', 'application/xml')
        $null = $contentTypes.DocumentElement.AppendChild($override)
        Write-ZipEntryText $Archive $contentTypesName $contentTypes.OuterXml
    } elseif ($override.GetAttribute('ContentType') -ne 'application/xml') {
        $override.SetAttribute('ContentType', 'application/xml')
        Write-ZipEntryText $Archive $contentTypesName $contentTypes.OuterXml
    }
}

function Read-CustomUiXml([string] $Path) {
    try { [xml]$xml = [IO.File]::ReadAllText($Path, $script:Utf8) }
    catch { throw "XML Custom UI no válido: $($_.Exception.Message)" }
    if (-not $xml.DocumentElement -or $xml.DocumentElement.LocalName -ne 'customUI') {
        throw 'XML Custom UI no válido: raíz requerida customUI.'
    }
    return [IO.File]::ReadAllText($Path, $script:Utf8)
}

function Export-CustomUi([string] $Workbook, [string] $SourceRoot) {
    Assert-CustomUiWorkbook $Workbook
    Import-CustomUiAssemblies
    $destination = Join-Path $SourceRoot 'custom-ui'
    New-Item -ItemType Directory -Path $destination -Force | Out-Null
    $stream = [IO.File]::Open($Workbook, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        $archive = New-Object IO.Compression.ZipArchive($stream, 0, $false)
        try {
            $found = 0
            $exported = @{}
            foreach ($entry in @($archive.Entries | Where-Object { $_.FullName.StartsWith('customUI/') -and -not $_.FullName.EndsWith('/') })) {
                $relative = $entry.FullName.Substring('customUI/'.Length).Replace('/', '\')
                $target = Join-Path $destination $relative
                New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
                $input = $entry.Open()
                $output = [IO.File]::Open($target, [IO.FileMode]::Create, [IO.FileAccess]::Write)
                try { $input.CopyTo($output) } finally { $output.Dispose(); $input.Dispose() }
                $exported[$relative] = $true
                $found++
            }
            if ($found -eq 0) { throw 'El libro no contiene Custom UI Ribbon.' }
            foreach ($existing in @(Get-ChildItem -LiteralPath $destination -File -Recurse)) {
                $relative = $existing.FullName.Substring($destination.TrimEnd('\').Length + 1)
                if (-not $exported.ContainsKey($relative)) { Remove-Item -LiteralPath $existing.FullName -Force }
            }
        } finally { $archive.Dispose() }
    } finally { $stream.Dispose() }
}

function Import-CustomUi([string] $Workbook, [string] $SourceRoot) {
    Assert-CustomUiWorkbook $Workbook
    Import-CustomUiAssemblies
    $source = Join-Path $SourceRoot 'custom-ui'
    $changes = @{}
    foreach ($file in @(Get-ChildItem -LiteralPath $source -File -Recurse -ErrorAction SilentlyContinue)) {
        $relative = $file.FullName.Substring($source.TrimEnd('\').Length + 1).Replace('\', '/')
        if ($relative -in 'customUI.xml', 'customUI14.xml') { $null = Read-CustomUiXml $file.FullName }
        $changes['customUI/' + $relative] = [IO.File]::ReadAllBytes($file.FullName)
    }
    if ($changes.Count -eq 0) { throw 'No hay archivos Custom UI para guardar.' }
    $temporary = $Workbook + '.custom-ui-' + [guid]::NewGuid().ToString('N') + '.tmp'
    Copy-Item -LiteralPath $Workbook -Destination $temporary -ErrorAction Stop
    try {
        $stream = [IO.File]::Open($temporary, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $archive = New-Object IO.Compression.ZipArchive($stream, 2, $false)
            try {
                foreach ($existing in @($archive.Entries | Where-Object { $_.FullName.StartsWith('customUI/') -and -not $_.FullName.EndsWith('/') })) {
                    if (-not $changes.ContainsKey($existing.FullName)) { $existing.Delete() }
                }
                foreach ($part in $changes.Keys) {
                    $previous = $archive.GetEntry($part)
                    if ($previous) { $previous.Delete() }
                    $entry = $archive.CreateEntry($part)
                    $output = $entry.Open()
                    try { $output.Write($changes[$part], 0, $changes[$part].Length) } finally { $output.Dispose() }
                    if ($part -in $script:CustomUiParts) { Register-CustomUiPart $archive $part }
                }
            } finally { $archive.Dispose() }
        } finally { $stream.Dispose() }
        Move-Item -LiteralPath $temporary -Destination $Workbook -Force
    } catch {
        Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue
        throw "No se pudo guardar Custom UI: $($_.Exception.Message)"
    }
}

function Test-CustomUiWorkbookOpen([string] $Workbook) {
    $excel = $null
    try { $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') }
    catch { return }
    try {
        foreach ($candidate in @($excel.Workbooks)) {
            if ($candidate.FullName -ieq $Workbook) {
                throw 'Cierra el libro Excel antes de usar vba ui.'
            }
        }
    } finally {
        if ($excel) { [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
    }
}

function Get-CustomUiProjectPaths([string] $Path) {
    $pathInfo = Get-Item -LiteralPath $Path
    if ($pathInfo.PSIsContainer) {
        $root = $pathInfo.FullName
        $configPath = Join-Path $root '.vba\project.json'
        if (Test-Path -LiteralPath $configPath) {
            $config = [IO.File]::ReadAllText($configPath, $script:Utf8) | ConvertFrom-Json
            $workbook = [IO.Path]::GetFullPath((Join-Path $root $config.Workbook))
            $source = [IO.Path]::GetFullPath((Join-Path $root $config.Source))
        } else {
            $books = @(Get-ChildItem -LiteralPath $root -File | Where-Object { $_.Extension -eq '.xlsm' -and $_.Name -notlike '~$*' })
            $excelFolder = Join-Path $root 'excel'
            if (Test-Path -LiteralPath $excelFolder) {
                $books += @(Get-ChildItem -LiteralPath $excelFolder -File | Where-Object { $_.Extension -eq '.xlsm' -and $_.Name -notlike '~$*' })
            }
            if ($books.Count -ne 1) { throw 'La carpeta debe contener exactamente un libro .xlsm para usar Custom UI.' }
            $workbook = $books[0].FullName
            $source = Join-Path $root 'src'
        }
    } else {
        $workbook = $pathInfo.FullName
        $root = $pathInfo.DirectoryName
        $source = Join-Path $root 'src'
    }
    Assert-CustomUiWorkbook $workbook
    return @{ Root = $root; Workbook = $workbook; Source = $source; Meta = (Join-Path $root '.vba') }
}

function Get-CustomUiFingerprint([string] $SourceRoot) {
    $folder = Join-Path $SourceRoot 'custom-ui'
    return ((Get-ChildItem -LiteralPath $folder -File -Recurse -ErrorAction SilentlyContinue | Sort-Object FullName | ForEach-Object {
        $_.FullName.Substring($folder.TrimEnd('\').Length + 1) + ':' + (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
    }) -join ';')
}

function New-CustomUiStarter([string] $SourceRoot) {
    $folder = Join-Path $SourceRoot 'custom-ui'
    $images = Join-Path $folder 'images'
    $relationships = Join-Path $folder '_rels'
    New-Item -ItemType Directory -Path $images -Force | Out-Null
    New-Item -ItemType Directory -Path $relationships -Force | Out-Null
    $xmlPath = Join-Path $folder 'customUI14.xml'
    if (-not (Test-Path -LiteralPath $xmlPath)) {
        $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
            '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="tabExcelNegocios" label="Excel negocios"><group id="groupVba" label="VBA"><labelControl id="labelVba" label="Macros y módulos" /></group><group id="groupCustomUi" label="Custom UI"><labelControl id="labelCustomUi" label="Pestañas y controles" /></group><group id="groupProject" label="Proyecto"><labelControl id="labelProject" label="Libro y archivos fuente" /></group></tab></tabs></ribbon></customUI>'
        [IO.File]::WriteAllText($xmlPath, $xml, $script:Utf8)
    }
    return $folder
}

function Update-CustomUiStarter([string] $SourceRoot) {
    $xmlPath = Join-Path (Join-Path $SourceRoot 'custom-ui') 'customUI14.xml'
    if (-not (Test-Path -LiteralPath $xmlPath -PathType Leaf)) { return $false }
    try { [xml]$xml = [IO.File]::ReadAllText($xmlPath, $script:Utf8) }
    catch { return $false }
    if ($xml.DocumentElement.LocalName -ne 'customUI' -or
        $xml.DocumentElement.NamespaceURI -ne 'http://schemas.microsoft.com/office/2009/07/customui') { return $false }
    $ribbon = $xml.DocumentElement.SelectSingleNode("*[local-name()='ribbon']")
    if (-not $ribbon) { return $false }
    $tabs = $ribbon.SelectSingleNode("*[local-name()='tabs']")
    if (-not $tabs) { return $false }
    $tabNodes = @($tabs.SelectNodes("./*[local-name()='tab']"))
    if ($tabNodes.Count -ne 1) { return $false }
    $tab = $tabNodes[0]
    if ($tab.GetAttribute('id') -ne 'tabExcelNegocios' -or $tab.GetAttribute('label') -ne 'Excel negocios' -or $tab.Attributes.Count -ne 2) { return $false }
    $groups = @($tab.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
    if ($groups.Count -gt 1) { return $false }
    if ($groups.Count -eq 1) {
        $group = $groups[0]
        if ($group.LocalName -ne 'group' -or $group.GetAttribute('id') -ne 'groupExcelNegocios' -or $group.GetAttribute('label') -ne ' ' -or $group.Attributes.Count -ne 2) { return $false }
        $controls = @($group.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
        if ($controls.Count -gt 1) { return $false }
        if ($controls.Count -eq 1) {
            $control = $controls[0]
            if ($control.LocalName -ne 'labelControl' -or $control.GetAttribute('id') -ne 'labelExcelNegocios' -or $control.GetAttribute('label') -ne 'Excel negocios' -or $control.Attributes.Count -ne 2) { return $false }
        }
        $null = $tab.RemoveChild($group)
    }
    $starterGroups = @(
        @{ Id = 'groupVba'; Label = 'VBA'; ControlId = 'labelVba'; ControlLabel = 'Macros y módulos' },
        @{ Id = 'groupCustomUi'; Label = 'Custom UI'; ControlId = 'labelCustomUi'; ControlLabel = 'Pestañas y controles' },
        @{ Id = 'groupProject'; Label = 'Proyecto'; ControlId = 'labelProject'; ControlLabel = 'Libro y archivos fuente' }
    )
    foreach ($starter in $starterGroups) {
        $group = $xml.CreateElement('group', $xml.DocumentElement.NamespaceURI)
        $group.SetAttribute('id', $starter.Id)
        $group.SetAttribute('label', $starter.Label)
        $label = $xml.CreateElement('labelControl', $xml.DocumentElement.NamespaceURI)
        $label.SetAttribute('id', $starter.ControlId)
        $label.SetAttribute('label', $starter.ControlLabel)
        $null = $group.AppendChild($label)
        $null = $tab.AppendChild($group)
    }
    [IO.File]::WriteAllText($xmlPath, $xml.OuterXml, $script:Utf8)
    return $true
}

function Start-CustomUiProject([string] $Path, [switch] $Once) {
    $project = Get-CustomUiProjectPaths $Path
    New-Item -ItemType Directory -Path $project.Meta -Force | Out-Null
    $lock = $null
    try {
        $lock = Acquire-VbaSessionLock $project.Meta 'ui'
        Test-CustomUiWorkbookOpen $project.Workbook
        $configPath = Join-Path $project.Meta 'project.json'
        if (-not (Test-Path -LiteralPath $configPath)) {
            $layout = @{
                Workbook = 'excel\' + (Split-Path -Leaf $project.Workbook)
                Source = $project.Source.Substring($project.Root.TrimEnd('\').Length + 1)
                Flat = $false
            } | ConvertTo-Json
            $project.Workbook = Move-VbaWorkbookToExcel $project.Workbook $project.Root $configPath $layout
        }
        $folder = Join-Path $project.Source 'custom-ui'
        $hasCustomUiFiles = $false
        if (Test-Path -LiteralPath $folder -PathType Container) {
            $hasCustomUiFiles = @(Get-ChildItem -LiteralPath $folder -File -Recurse -ErrorAction SilentlyContinue).Count -gt 0
        }
        if (-not $hasCustomUiFiles) {
            try {
                Export-CustomUi $project.Workbook $project.Source
                Write-Host "Custom UI extraído: $folder" -ForegroundColor Cyan
            } catch {
                if ($_.Exception.Message -notmatch 'El libro no contiene Custom UI Ribbon\.') { throw }
                $folder = New-CustomUiStarter $project.Source
                Import-CustomUi $project.Workbook $project.Source
                Write-Host "Ribbon inicial creado: $folder" -ForegroundColor Green
            }
        } else {
            if (Update-CustomUiStarter $project.Source) {
                Write-Host 'Plantilla Excel negocios actualizada con grupos de desarrollo.' -ForegroundColor Cyan
            }
            Import-CustomUi $project.Workbook $project.Source
            Write-Host "Libro actualizado desde Custom UI: $folder" -ForegroundColor Green
        }
        Write-Host 'Abre de nuevo el libro en Excel para ver el Ribbon.' -ForegroundColor Yellow
        if ($Once) { return }
        Write-Host "Editando Custom UI: $folder`nGuarda XML para actualizar libro cerrado. Ctrl+C detiene vigilancia." -ForegroundColor Yellow
        $lastSource = Get-CustomUiFingerprint $project.Source
        $lastBookWrite = (Get-Item -LiteralPath $project.Workbook).LastWriteTimeUtc.Ticks
        $failedSource = $null
        $failedBookWrite = $null
        while ($true) {
            Start-Sleep -Milliseconds 500
            $currentSource = $null
            $currentBookWrite = $null
            try {
                $currentSource = Get-CustomUiFingerprint $project.Source
                $currentBookWrite = (Get-Item -LiteralPath $project.Workbook).LastWriteTimeUtc.Ticks
                if ($currentSource -eq $failedSource -and $currentBookWrite -eq $failedBookWrite) { continue }
                if ($currentSource -ne $lastSource) {
                    Start-Sleep -Milliseconds 250
                    if ((Get-CustomUiFingerprint $project.Source) -ne $currentSource) { continue }
                    Import-CustomUi $project.Workbook $project.Source
                    $lastSource = Get-CustomUiFingerprint $project.Source
                    $lastBookWrite = (Get-Item -LiteralPath $project.Workbook).LastWriteTimeUtc.Ticks
                    $failedSource = $null
                    $failedBookWrite = $null
                    Write-Host 'Custom UI actualizado en libro. Abre de nuevo Excel para ver el Ribbon.' -ForegroundColor Green
                } elseif ($currentBookWrite -ne $lastBookWrite) {
                    Export-CustomUi $project.Workbook $project.Source
                    $lastSource = Get-CustomUiFingerprint $project.Source
                    $lastBookWrite = (Get-Item -LiteralPath $project.Workbook).LastWriteTimeUtc.Ticks
                    $failedSource = $null
                    $failedBookWrite = $null
                    Write-Host 'Custom UI actualizado desde libro.' -ForegroundColor Cyan
                }
            } catch {
                Write-Warning $_.Exception.Message
                if ($null -ne $currentSource -and $null -ne $currentBookWrite) {
                    $failedSource = $currentSource
                    $failedBookWrite = $currentBookWrite
                }
            }
        }
    } finally { Release-VbaSessionLock $lock }
}

function Write-VbaText([string] $Path, [string] $Text) {
    [IO.File]::WriteAllText($Path, $Text, $script:Utf8)
}

function New-VbaTemp {
    $path = Join-Path ([IO.Path]::GetTempPath()) ('vba-dev-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $path | Out-Null
    return $path
}

function Remove-VbaTemp([string] $Path) {
    $full = [IO.Path]::GetFullPath($Path)
    $parent = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\')
    if ([IO.Path]::GetDirectoryName($full) -ine $parent -or [IO.Path]::GetFileName($full) -notlike 'vba-dev-*') {
        throw "Unsafe temporary directory: $Path"
    }
    if (Test-Path -LiteralPath $full) { Remove-Item -LiteralPath $full -Recurse -Force }
}

function Get-VbaLayout([int] $Type) {
    switch ($Type) {
        1 { return @('modules', '.bas') }
        2 { return @('classes', '.cls') }
        3 { return @('forms', '.frm') }
        100 { return @('documents', '.cls') }
        default { throw "Unsupported VBA component type: $Type" }
    }
}

function Export-VbaProject($Project, [string] $Root, [switch] $Flat) {
    # Root is always a fresh staging directory; Export cannot overwrite files.
    foreach ($component in @($Project.VBComponents)) {
        $layout = Get-VbaLayout ([int]$component.Type)
        $folder = $Root
        if (-not $Flat) { $folder = Join-Path $Root $layout[0] }
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        $target = Join-Path $folder ($component.Name + $layout[1])
        $component.Export($target)
        $text = [IO.File]::ReadAllText($target, $script:Ansi)
        Write-VbaText $target $text
    }
}

function Get-VbaSnapshot([string] $Root) {
    $map = @{}
    foreach ($file in @(Get-ChildItem -LiteralPath $Root -File -Recurse | Where-Object { $_.Extension -in '.bas', '.cls', '.frm' })) {
        $text = [IO.File]::ReadAllText($file.FullName, $script:Utf8)
        $match = [regex]::Match($text, '(?m)^Attribute VB_Name = "([^"]+)"\s*$')
        if (-not $match.Success) { throw "File '$($file.Name)' must contain Attribute VB_Name." }
        $name = $match.Groups[1].Value
        if ($map.ContainsKey($name)) { throw "Duplicate VBA component name: $name" }
        $relative = $file.FullName.Substring($Root.TrimEnd('\').Length + 1)
        $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
        $textHash = $hash
        $binaryHash = ''
        $binary = [IO.Path]::ChangeExtension($file.FullName, '.frx')
        if ($file.Extension -eq '.frm') {
            if ($text -match 'OleObjectBlob\s*=\s*"([^"]+)"' -and $Matches[1] -cne ($file.BaseName + '.frx')) {
                throw "Form '$($file.Name)' must reference '$($file.BaseName).frx' in the same folder."
            }
            if ($text -match 'OleObjectBlob' -and -not (Test-Path -LiteralPath $binary)) {
                throw "Missing form resource: $binary"
            }
            if (Test-Path -LiteralPath $binary) {
                $binaryHash = (Get-FileHash -LiteralPath $binary -Algorithm SHA256).Hash
                $hash += ':' + $binaryHash
            }
        }
        $map[$name] = @{ Path = $relative; Hash = $hash; TextHash = $textHash; BinaryHash = $binaryHash }
    }
    return $map
}

function Read-VbaState([string] $Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $json = [IO.File]::ReadAllText($Path, $script:Utf8) | ConvertFrom-Json
    $state = @{ Source = @{}; Book = @{} }
    foreach ($side in @('Source', 'Book')) {
        foreach ($entry in $json.$side.PSObject.Properties) {
            $state[$side][$entry.Name] = @{
                Path = $entry.Value.Path; Hash = $entry.Value.Hash
                TextHash = $entry.Value.TextHash; BinaryHash = $entry.Value.BinaryHash
            }
        }
    }
    return $state
}

function Get-VbaFingerprint($Snapshot) {
    return ((@($Snapshot.Keys | Sort-Object) | ForEach-Object {
        $_ + '|' + $Snapshot[$_].Path + '|' + $Snapshot[$_].Hash
    }) -join ';')
}

function Save-VbaState([string] $Path, $Source, $Book) {
    $temp = $Path + '.tmp'
    Write-VbaText $temp (@{ Source = $Source; Book = $Book } | ConvertTo-Json -Depth 6)
    Move-Item -LiteralPath $temp -Destination $Path -Force
}

function Get-VbaChangePlan($Source, $Book, $State, [switch] $Bidirectional) {
    $actions = @()
    $names = @(@($Source.Keys) + @($Book.Keys) + @($State.Source.Keys) + @($State.Book.Keys) | Sort-Object -Unique)
    foreach ($name in $names) {
        $sourceHash = if ($Source.ContainsKey($name)) { $Source[$name].Hash } else { '' }
        # FRX exports contain changing timestamps and padding. Compare Excel's text,
        # and preserve its current binary resources on external code-only edits.
        $bookHash = if ($Book.ContainsKey($name)) { $Book[$name].TextHash } else { '' }
        $baseSource = if ($State.Source.ContainsKey($name)) { $State.Source[$name].Hash } else { '' }
        $baseBook = if ($State.Book.ContainsKey($name)) { $State.Book[$name].TextHash } else { '' }
        $sourceChanged = $sourceHash -ne $baseSource
        $bookChanged = $bookHash -ne $baseBook
        if ($sourceChanged) { $actions += @{ Name = $name; Direction = 'Push' } }
        elseif ($Source.ContainsKey($name)) {
            if (-not $Book.ContainsKey($name)) {
                # An Excel deletion propagates only when no local edits are pending.
                $direction = if ($State.Book.ContainsKey($name)) { 'Pull' } else { 'Push' }
                $actions += @{ Name = $name; Direction = $direction }
            }
            elseif ($bookChanged) {
                $direction = if ($Bidirectional) { 'Pull' } else { 'Push' }
                $actions += @{ Name = $name; Direction = $direction }
            }
        }
        elseif ($Book.ContainsKey($name)) {
            # First appearance of a component created inside Excel.
            $actions += @{ Name = $name; Direction = 'Pull' }
        }
    }
    return $actions
}

function Get-VbaDocumentCode([string] $Text) {
    # Strip the export preamble only before VB_Name. Preserve every End Sub/Function.
    $lines = $Text -split '\r?\n'
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match '^Attribute VB_Name = ') { $start = $i + 1; break }
    }
    if ($start -lt 0) { throw 'Missing Attribute VB_Name in document module.' }
    $code = @()
    for ($i = $start; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -notmatch '^Attribute ') { $code += $lines[$i] }
    }
    return ($code -join "`r`n")
}

function Copy-VbaComponent([string] $From, [string] $To, $Entry, $OldEntry) {
    if ($OldEntry) {
        $old = Join-Path $To $OldEntry.Path
        if (-not $Entry -or $OldEntry.Path -ine $Entry.Path) {
            if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force }
            if ([IO.Path]::GetExtension($old) -eq '.frm') {
                $oldBinary = [IO.Path]::ChangeExtension($old, '.frx')
                if (Test-Path -LiteralPath $oldBinary) { Remove-Item -LiteralPath $oldBinary -Force }
            }
        }
    }
    if (-not $Entry) { return }
    $target = Join-Path $To $Entry.Path
    New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $From $Entry.Path) -Destination $target -Force
    if ([IO.Path]::GetExtension($target) -eq '.frm') {
        $binary = [IO.Path]::ChangeExtension((Join-Path $From $Entry.Path), '.frx')
        $targetBinary = [IO.Path]::ChangeExtension($target, '.frx')
        if (Test-Path -LiteralPath $binary) { Copy-Item -LiteralPath $binary -Destination $targetBinary -Force }
        elseif (Test-Path -LiteralPath $targetBinary) { Remove-Item -LiteralPath $targetBinary -Force }
    }
}

function Copy-VbaEntryWithSourcePath($BookEntry, $SourceEntry) {
    if (-not $BookEntry) { return $null }
    $entry = @{}
    foreach ($key in $BookEntry.Keys) { $entry[$key] = $BookEntry[$key] }
    # Excel knows the component type, but not the user's folder architecture.
    if ($SourceEntry) { $entry.Path = $SourceEntry.Path }
    return $entry
}

function Copy-VbaExportToSourcePath([string] $ExportRoot, [string] $SourceRoot, $BookEntry, $SourceEntry) {
    if (-not $BookEntry) {
        Copy-VbaComponent $ExportRoot $SourceRoot $null $SourceEntry
        return $null
    }
    $entry = Copy-VbaEntryWithSourcePath $BookEntry $SourceEntry
    if ($SourceEntry -and $SourceEntry.Path -ine $entry.Path) {
        Copy-VbaComponent $ExportRoot $SourceRoot $null $SourceEntry
    }
    $origin = Join-Path $ExportRoot $BookEntry.Path
    $target = Join-Path $SourceRoot $entry.Path
    New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
    Copy-Item -LiteralPath $origin -Destination $target -Force
    if ([IO.Path]::GetExtension($origin) -ieq '.frm') {
        $originBinary = [IO.Path]::ChangeExtension($origin, '.frx')
        $targetBinary = [IO.Path]::ChangeExtension($target, '.frx')
        if (Test-Path -LiteralPath $originBinary) { Copy-Item -LiteralPath $originBinary -Destination $targetBinary -Force }
        elseif (Test-Path -LiteralPath $targetBinary) { Remove-Item -LiteralPath $targetBinary -Force }
    }
    return $entry
}

function Import-VbaComponent($Project, [string] $Name, [string] $Root, $Entry) {
    $existing = @($Project.VBComponents) | Where-Object { $_.Name -ieq $Name } | Select-Object -First 1
    if (-not $Entry) {
        if ($existing -and [int]$existing.Type -eq 100) { throw "Cannot delete document '$Name'. Clear its code instead." }
        if ($existing) { $Project.VBComponents.Remove($existing) }
        return
    }
    $path = Join-Path $Root $Entry.Path
    $text = [IO.File]::ReadAllText($path, $script:Utf8)
    if ($existing -and [int]$existing.Type -eq 100) {
        $code = Get-VbaDocumentCode $text
        $module = $existing.CodeModule
        if ($module.CountOfLines -gt 0) { $module.DeleteLines(1, $module.CountOfLines) }
        if ($code.Trim().Length -gt 0) { $module.InsertLines(1, $code) }
        return
    }
    if ($Entry.Path -match '(^|[\\/])documents[\\/]') { throw "Document '$Name' does not exist in this workbook." }
    if ($existing -and [int]$existing.Type -eq 1 -and [IO.Path]::GetExtension($path) -ieq '.bas') {
        # Replace code in place. Removing/re-importing a standard module can leave
        # Excel waiting on a VBE file dialog and lose the original module on failure.
        $code = Get-VbaDocumentCode $text
        $module = $existing.CodeModule
        if ($module.CountOfLines -gt 0) { $module.DeleteLines(1, $module.CountOfLines) }
        # AddFromString can append a stray () when code contains continued
        # Declare/Alias statements. InsertLines preserves the supplied text.
        if ($code.Trim().Length -gt 0) { $module.InsertLines(1, $code) }
        return
    }
    $temp = New-VbaTemp
    try {
        $importPath = Join-Path $temp ([IO.Path]::GetFileName($path))
        # Convert before removing the existing component; unsupported characters fail safely.
        [IO.File]::WriteAllText($importPath, $text, $script:Ansi)
        $binary = [IO.Path]::ChangeExtension($path, '.frx')
        if ([IO.Path]::GetExtension($path) -eq '.frm' -and (Test-Path -LiteralPath $binary)) {
            Copy-Item -LiteralPath $binary -Destination ([IO.Path]::ChangeExtension($importPath, '.frx'))
        }
        if ($existing) { $Project.VBComponents.Remove($existing) }
        $imported = $Project.VBComponents.Import($importPath)
        if ($imported.Name -cne $Name) {
            $importedName = $imported.Name
            try { $Project.VBComponents.Remove($imported) } catch { }
            throw "Excel imported '$Name' as '$importedName'; the renamed component was removed."
        }
    } finally { Remove-VbaTemp $temp }
}

function Remove-VbaWorksheet($Book, [string] $CodeName) {
    $sheet = @($Book.Worksheets) | Where-Object { $_.CodeName -ieq $CodeName } | Select-Object -First 1
    if (-not $sheet) { throw "Document '$CodeName' is not a worksheet in this workbook." }
    if ($Book.Worksheets.Count -le 1) { throw "Cannot delete the last worksheet '$CodeName'." }
    if ($Book.ProtectStructure) { throw "Cannot delete worksheet '$CodeName': workbook structure is protected." }
    $alerts = $Book.Application.DisplayAlerts
    $visibility = $sheet.Visible
    try {
        $Book.Application.DisplayAlerts = $false
        # Excel rejects Delete while a sheet is VeryHidden; keep it hidden from the UI.
        if ($visibility -eq 2) { $sheet.Visible = 0 }
        $sheet.Delete()
    } catch {
        try { $sheet.Visible = $visibility } catch { }
        throw
    } finally {
        $Book.Application.DisplayAlerts = $alerts
    }
}

function Wait-VbaProjectAccess($Project,
    [ValidateRange(1, 3600)] [int] $TimeoutSeconds = 300,
    [ValidateRange(10, 1000)] [int] $PollMilliseconds = 250) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ($timer.Elapsed.TotalSeconds -lt $TimeoutSeconds) {
        try {
            $protection = $Project.Protection
            if ($null -ne $protection -and [int]$protection -eq 0) {
                # Office can remain busy after accepting the password. Wait until
                # the project is actually readable, not just marked unlocked.
                $count = $Project.VBComponents.Count
                if ($null -ne $count) { return }
            }
        } catch {
            # Modal Office dialogs can reject COM calls while the user is typing.
        }
        Start-Sleep -Milliseconds $PollMilliseconds
    }
    throw "Se agoto la espera de $TimeoutSeconds segundos para acceder al VBA. Excel permanece abierto. Termina el desbloqueo, cierra sus cuadros de dialogo y vuelve a ejecutar el comando."
}

function Start-VbaPasswordEntry($Excel, [string] $Password) {
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'
    $runspace.Open()
    $worker = [powershell]::Create()
    $worker.Runspace = $runspace
    try {
        $script = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Enter-VbaPassword.ps1'))
        $null = $worker.AddScript($script).AddArgument([long]$Excel.Hwnd).AddArgument($Password)
        return @{ Worker = $worker; Runspace = $runspace; Handle = $worker.BeginInvoke() }
    } catch {
        $worker.Dispose()
        $runspace.Dispose()
        throw
    }
}

function Complete-VbaPasswordEntry($Entry) {
    if (-not $Entry) { return }
    try {
        $null = $Entry.Worker.EndInvoke($Entry.Handle)
        if ($Entry.Worker.Streams.Error.Count) {
            throw $Entry.Worker.Streams.Error[0].Exception
        }
    } finally {
        $Entry.Worker.Dispose()
        $Entry.Runspace.Dispose()
    }
}

function Get-DefaultVbaPassword {
    return $script:DefaultVbaPassword
}

function Test-VbaProjectUnlocked($Project, [int] $TimeoutSeconds = 3) {
    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ($timer.Elapsed.TotalSeconds -lt $TimeoutSeconds) {
        try {
            if ([int]$Project.Protection -eq 0 -and $Project.VBComponents.Count -ge 0) { return $true }
        } catch { }
        Start-Sleep -Milliseconds 250
    }
    return $false
}

function Unlock-VbaProject($Excel, $Project, [int] $TimeoutSeconds = 300, [string] $Clave, [string] $ClavePredeterminada) {
    if ([int]$Project.Protection -eq 0) { return }
    $vbe = $Excel.VBE
    $wasVisible = $vbe.MainWindow.Visible
    $Excel.Visible = $true
    $vbe.MainWindow.Visible = $true
    $vbe.ActiveVBProject = $Project
    # Project Properties invokes Office's own password dialog for a locked project.
    # VBIDE has no supported Unprotect(password) method. Keep secrets inside Office.
    $command = $vbe.CommandBars.FindControl(1, 2578)
    if (-not $command -or -not $command.Enabled) {
        throw 'No se pudo abrir el dialogo VBA. En Excel pulsa Alt+F11, abre tu proyecto, introduce su contrasena y vuelve a ejecutar el comando.'
    }
    $usarClavePredeterminada = [string]::IsNullOrEmpty($Clave) -and -not [string]::IsNullOrEmpty($ClavePredeterminada)
    if ($usarClavePredeterminada) {
        Write-Host 'Proyecto VBA protegido. Probando clave predeterminada; si falla, Excel pedira la clave manual.' -ForegroundColor Yellow
    } elseif ([string]::IsNullOrEmpty($Clave)) {
        Write-Host 'Proyecto VBA protegido. Introduce su contrasena en la ventana de Excel.' -ForegroundColor Yellow
        Write-Host 'Si aparecen las propiedades del proyecto, cierra ese cuadro para continuar.' -ForegroundColor Yellow
    } else {
        Write-Host 'Proyecto VBA protegido. Introduciendo clave proporcionada en Excel.' -ForegroundColor Yellow
    }
    Write-Host 'Esperando acceso al codigo. Si cancelas en Excel, pulsa Ctrl+C aqui para detener la espera.' -ForegroundColor Yellow
    $entry = $null
    try {
        if (-not [string]::IsNullOrEmpty($Clave)) { $entry = Start-VbaPasswordEntry $Excel $Clave }
        elseif ($usarClavePredeterminada) { $entry = Start-VbaPasswordEntry $Excel $ClavePredeterminada }
        $command.Execute()
        try { Complete-VbaPasswordEntry $entry }
        catch {
            if (-not $usarClavePredeterminada) { throw }
            Write-Host 'No se pudo confirmar el intento automatico. Continúa en la ventana de Excel.' -ForegroundColor Yellow
        }
        $entry = $null
    } finally {
        if ($entry) {
            $entry.Worker.Dispose()
            $entry.Runspace.Dispose()
        }
    }
    if ($usarClavePredeterminada -and -not (Test-VbaProjectUnlocked $Project)) {
        Write-Host 'La clave predeterminada no funciono. Cierra el aviso de Excel si aparece e introduce la clave en la ventana VBA.' -ForegroundColor Yellow
    }
    # Execute may return while the password dialog is still open.
    Wait-VbaProjectAccess $Project -TimeoutSeconds $TimeoutSeconds
    $vbe.MainWindow.Visible = $wasVisible
    Write-Host 'Proyecto VBA desbloqueado. Continuando sincronizacion.' -ForegroundColor Green
}

function Get-VbaAccessibleProject($Excel, $Book, [string] $Clave, [string] $ClavePredeterminada) {
    try {
        $project = $Book.VBProject
        $null = $project.Protection
    } catch {
        throw 'Excel no permite acceder al proyecto VBA. Activa: Archivo > Opciones > Centro de confianza > Configuracion del Centro de confianza > Configuracion de macros > Confiar en el acceso al modelo de objetos de proyectos de VBA. Este permiso es distinto de la contrasena.'
    }
    if ([int]$project.Protection -ne 0) {
        $Book.Activate()
        Unlock-VbaProject $Excel $project -Clave $Clave -ClavePredeterminada $ClavePredeterminada
    }
    try { $null = $project.VBComponents.Count }
    catch { throw 'No se pudieron leer los modulos VBA. Comprueba que el proyecto este desbloqueado y que Excel permita acceder al modelo de objetos VBA.' }
    return $project
}

function Connect-VbaWorkbook([string] $Path, [switch] $Visible, [string] $Clave) {
    $excel = $null
    $book = $null
    $owned = $false
    $keepOpenOnError = $false
    try {
        $missingDocuments = @(Get-VbaMissingDocumentModules $Path)
        try {
            $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
            foreach ($candidate in @($excel.Workbooks)) {
                if ($candidate.FullName -ieq $Path) { $book = $candidate; break }
            }
        } catch { $excel = $null }
        if ($book -and $missingDocuments.Count) {
            throw 'El libro abierto tiene modulos de hojas sin guardar. Guarda tus cambios, cierralo y ejecuta vba dev . para repararlo antes de iniciar sus macros.'
        }
        if (-not $book) {
            if ($excel) { [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
            $excel = New-Object -ComObject Excel.Application
            $owned = $true
            # Display Excel BEFORE Open: Office requests opening/write passwords
            # natively when their optional arguments are omitted.
            $excel.Visible = $true
            if ($missingDocuments.Count) {
                Repair-VbaDocumentModules $excel $Path $missingDocuments
            }
            $events = $excel.EnableEvents
            $security = $excel.AutomationSecurity
            $alerts = $excel.DisplayAlerts
            try {
                # Workbook events can run incomplete sheet code before source sync.
                # Ribbon callbacks are registered by Office independently of EnableEvents.
                $excel.EnableEvents = $false
                $excel.DisplayAlerts = $true
                $excel.AutomationSecurity = 2 # Respect the user's Trust Center settings.
                $book = $excel.Workbooks.Open($Path, 0, $false)
            } finally {
                foreach ($setting in @(@('EnableEvents', $events), @('AutomationSecurity', $security), @('DisplayAlerts', $alerts))) {
                    try { $excel.($setting[0]) = $setting[1] }
                    catch { Write-Warning "No se pudo restaurar $($setting[0]) de Excel: $($_.Exception.Message)" }
                }
            }
        }
        if ($book.ReadOnly) { throw 'Workbook is read-only or open in another Excel instance. Close that copy and retry.' }
        $keepOpenOnError = $true
        $clavePredeterminada = $null
        if ([string]::IsNullOrEmpty($Clave)) { $clavePredeterminada = Get-DefaultVbaPassword }
        $project = Get-VbaAccessibleProject $excel $book -Clave $Clave -ClavePredeterminada $clavePredeterminada
        if ($Visible) { $excel.Visible = $true }
        elseif ($owned) { $excel.Visible = $false }
        return @{ Excel = $excel; Book = $book; Project = $project; Owned = $owned }
    } catch {
        if ($owned -and $excel -and -not $keepOpenOnError) {
            if ($book) { $book.Close($false) }
            $excel.Quit()
        }
        if ($excel) { [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
        throw
    }
}

function Get-VbaWorkbookErrorStatus([Exception] $Failure) {
    # Excel puede rechazar COM mientras muestra diálogos, procesa clics o guarda.
    # Error de consulta no demuestra que el libro se haya cerrado: reintentar.
    return 'Busy'
}

function Should-StopForClosedWorkbook([int] $MissingChecks) {
    return $MissingChecks -ge 3
}

function Get-VbaWorkbookStatus($Connection, [string] $Path) {
    try {
        # Check readiness BEFORE touching Workbooks. PowerShell COM property
        # access/enumeration can yield null instead of a catchable exception.
        if ($Connection.Excel.Ready -ne $true) { return 'Busy' }
        $books = $Connection.Excel.Workbooks
        if ($null -eq $books) { return 'Busy' }
        $count = $books.Count
        if ($null -eq $count) { return 'Busy' }
        for ($index = 1; $index -le $count; $index++) {
            $candidate = $books.Item($index)
            if ($null -eq $candidate) { return 'Busy' }
            $candidatePath = $candidate.FullName
            if ([string]::IsNullOrWhiteSpace($candidatePath)) { return 'Busy' }
            if ($candidatePath -ieq $Path) {
                return 'Open'
            }
        }
        if ($Connection.Excel.Ready -ne $true -or $books.Count -ne $count) { return 'Busy' }
        return 'Closed'
    } catch {
        return Get-VbaWorkbookErrorStatus $_.Exception
    }
}

function Should-CloseVbaOnExit([bool] $Once, [bool] $Started) {
    # Keep Excel available for diagnosis if the initial synchronization failed.
    # Successful sessions still save/close on Ctrl+C or after -Once.
    return $Started
}

function Disconnect-VbaWorkbook($Connection, [switch] $Close, [switch] $Save) {
    if (-not $Connection) { return }
    if ($Close) {
        try { $Connection.Book.Close([bool]$Save) }
        catch { Write-Warning 'No se pudo guardar y cerrar el libro; revisa Excel.' }
    }
    if ($Close -and $Connection.Owned) {
        try { $Connection.Excel.Quit() }
        catch { Write-Warning 'Excel sigue abierto. Puedes cerrarlo desde su ventana.' }
    }
    foreach ($key in @('Project', 'Book', 'Excel')) {
        try {
            if ($Connection[$key] -and [Runtime.InteropServices.Marshal]::IsComObject($Connection[$key])) {
                [Runtime.InteropServices.Marshal]::ReleaseComObject($Connection[$key]) | Out-Null
            }
        } catch { Write-Warning "No se pudo liberar referencia COM: $key" }
        finally { $Connection[$key] = $null }
    }
    [GC]::Collect()
    # Do not wait for COM finalizers: a pending Excel dialog can block them.
}

function Complete-VbaProjectCompilation($Excel, $Project) {
    # Persist valid compiled VBA and regenerated form registrations, not just
    # source text. Otherwise a saved book can fail when reopened outside dev.
    if ([int]$Project.Mode -ne 2) { throw 'Deten la ejecucion VBA antes de sincronizar el libro.' }
    $component = @($Project.VBComponents) | Where-Object { $_.CodeModule.CountOfLines -gt 0 } | Select-Object -First 1
    if (-not $component) { return }
    $vbe = $Excel.VBE
    $visible = $vbe.MainWindow.Visible
    $previousPane = $vbe.ActiveCodePane
    try {
        # Show selects this project for the native Compile command.
        $component.CodeModule.CodePane.Show()
        $compile = $vbe.CommandBars.FindControl(1, 578)
        if (-not $compile) { throw 'Excel no ofrece el comando Compilar VBAProject.' }
        if ($compile.Enabled) { $compile.Execute() }
        if ($compile.Enabled) {
            $location = ''
            try {
                $errorPane = $vbe.ActiveCodePane
                if ($errorPane) {
                    $startLine = 0; $startColumn = 0; $endLine = 0; $endColumn = 0
                    $errorPane.GetSelection([ref] $startLine, [ref] $startColumn, [ref] $endLine, [ref] $endColumn)
                    if ($startLine -gt 0) {
                        $moduleName = $errorPane.CodeModule.Parent.Name
                        $sourceLine = $errorPane.CodeModule.Lines($startLine, 1).Trim()
                        $location = " Excel senalo ${moduleName}:${startLine}: $sourceLine"
                    }
                }
            } catch { } # VBE may not expose a selection for every compile failure.
            throw "La compilacion VBA no termino.$location Revisa el error en el editor; no se guardo la sincronizacion."
        }
    } finally {
        if ($previousPane) { try { $previousPane.Show() } catch { } }
        $vbe.MainWindow.Visible = $visible
    }
}

function Sync-VbaProject($Connection, [string] $SourceRoot, [string] $StatePath, [switch] $Flat, [bool] $Backups = $false,
    [ValidateSet('Auto', 'Push', 'Pull')] [string] $Direction = 'Auto', [switch] $Bidirectional, [switch] $Compilar) {
    $stage = New-VbaTemp
    $sourceStage = New-VbaTemp
    $events = $Connection.Excel.EnableEvents
    try {
        Export-VbaProject $Connection.Project $stage -Flat:$Flat
        $bookMap = Get-VbaSnapshot $stage
        $sourceMap = Get-VbaSnapshot $SourceRoot
        foreach ($name in $sourceMap.Keys) { Copy-VbaComponent $SourceRoot $sourceStage $sourceMap[$name] $null }
        $sourceMap = Get-VbaSnapshot $sourceStage
        $state = Read-VbaState $StatePath
        if ($Direction -eq 'Pull') {
            $names = @(@($sourceMap.Keys) + @($bookMap.Keys) | Sort-Object -Unique)
            foreach ($name in $names) {
                $entry = Copy-VbaExportToSourcePath $stage $SourceRoot $bookMap[$name] $sourceMap[$name]
                if ($entry) { $sourceMap[$name] = $entry } else { $sourceMap.Remove($name) }
            }
            Save-VbaState $StatePath $sourceMap $bookMap
            Write-Host "Extracted $($bookMap.Count) components -> $SourceRoot" -ForegroundColor Cyan
            return
        }
        if ($Direction -eq 'Push') {
            if (-not $state) { $state = @{ Source = @{}; Book = @{} } }
            $state.Book = $bookMap
            foreach ($name in $sourceMap.Keys) { $state.Source[$name] = @{ Path = $sourceMap[$name].Path; Hash = '' } }
        }
        if (-not $state) {
            if ($sourceMap.Count -gt 0) { throw "Source folder is not empty and has no sync state: $SourceRoot. Choose an empty project folder for the first extraction." }
            foreach ($name in $bookMap.Keys) { Copy-VbaComponent $stage $SourceRoot $bookMap[$name] $null }
            Save-VbaState $StatePath $bookMap $bookMap
            Write-Host "Extracted $($bookMap.Count) components -> $SourceRoot" -ForegroundColor Cyan
            return
        }
        $actions = @(Get-VbaChangePlan $sourceMap $bookMap $state -Bidirectional:$Bidirectional)
        $push = @($actions | Where-Object { $_.Direction -eq 'Push' })
        if ($push.Count -gt 0) {
            # A removed tracked worksheet source deletes its matching Excel sheet.
            # Workbook and other document types cannot be deleted this way.
            $sheetsToDelete = @()
            foreach ($action in $push) {
                $component = @($Connection.Project.VBComponents) | Where-Object { $_.Name -ieq $action.Name } | Select-Object -First 1
                if ($component -and [int]$component.Type -eq 100 -and -not $sourceMap.ContainsKey($action.Name)) {
                    $sheet = @($Connection.Book.Worksheets) | Where-Object { $_.CodeName -ieq $action.Name } | Select-Object -First 1
                    if (-not $sheet -or -not $state.Source.ContainsKey($action.Name)) {
                        throw "Cannot delete document '$($action.Name)'. Only tracked worksheets can be deleted from src."
                    }
                    $sheetsToDelete += $action.Name
                }
            }
            if ($Connection.Book.Worksheets.Count -le $sheetsToDelete.Count) {
                throw 'Cannot delete all worksheets from the workbook.'
            }
            $Connection.Excel.EnableEvents = $false
            $backup = $null
            if ($Backups) {
                $backupRoot = Join-Path (Split-Path -Parent $StatePath) 'backups'
                New-Item -ItemType Directory -Path $backupRoot -Force | Out-Null
                $backup = Join-Path $backupRoot ((Get-Date -Format 'yyyyMMdd-HHmmss-fff') + '-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + [IO.Path]::GetExtension($Connection.Book.FullName))
                $Connection.Book.SaveCopyAs($backup)
            }
            $deletedSheets = @()
            try {
                foreach ($action in $push) {
                    $name = $action.Name
                    if ($Direction -eq 'Auto' -and $sourceMap.ContainsKey($name) -and $bookMap.ContainsKey($name) -and
                        $state.Source.ContainsKey($name) -and $sourceMap[$name].Path -like '*.frm' -and
                        $sourceMap[$name].BinaryHash -eq $state.Source[$name].BinaryHash) {
                        # The user edited code, not FRX. Retain the latest Excel controls/design.
                        $currentBinary = [IO.Path]::ChangeExtension((Join-Path $stage $bookMap[$name].Path), '.frx')
                        $stagedBinary = [IO.Path]::ChangeExtension((Join-Path $sourceStage $sourceMap[$name].Path), '.frx')
                        if (Test-Path -LiteralPath $currentBinary) { Copy-Item -LiteralPath $currentBinary -Destination $stagedBinary -Force }
                    }
                    if ($sheetsToDelete -contains $name) {
                        Remove-VbaWorksheet $Connection.Book $name
                        $deletedSheets += $name
                    } else {
                        Import-VbaComponent $Connection.Project $action.Name $sourceStage $sourceMap[$action.Name]
                    }
                }
                # Development must allow saving work in progress, including VBA
                # with unresolved procedures. Native Compile can also block on a dialog.
                if ($Compilar) { Complete-VbaProjectCompilation $Connection.Excel $Connection.Project }
                $Connection.Book.Save()
                if (-not $Connection.Book.Saved) { throw 'Excel did not save the workbook.' }
            } catch {
                $failure = $_
                foreach ($action in $push) {
                    if ($deletedSheets -contains $action.Name) { continue }
                    try { Import-VbaComponent $Connection.Project $action.Name $stage $bookMap[$action.Name] }
                    catch { Write-Warning $(if ($backup) { "Could not restore '$($action.Name)'. Backup: $backup" } else { "Could not restore '$($action.Name)' in memory." }) }
                }
                if ($deletedSheets.Count -gt 0) {
                    if ($backup) { Write-Warning "Deleted sheets cannot be restored in memory. Close without saving and use backup if needed: $backup" }
                    else { Write-Warning 'Deleted sheets cannot be restored in memory. Backups are disabled; close without saving to undo this sync.' }
                }
                $backupMessage = if ($backup) { " Backup: $backup" } else { ' Backups are disabled.' }
                throw "Sync failed: $($failure.Exception.Message). Previous VBA restored in memory where possible.$backupMessage"
            }
            foreach ($action in $push) { Write-Host "Excel <- $($action.Name)" -ForegroundColor Green }
        }
        foreach ($action in @($actions | Where-Object { $_.Direction -eq 'Pull' })) {
            $liveMap = Get-VbaSnapshot $SourceRoot
            $liveHash = if ($liveMap.ContainsKey($action.Name)) { $liveMap[$action.Name].Hash } else { '' }
            $expectedHash = if ($sourceMap.ContainsKey($action.Name)) { $sourceMap[$action.Name].Hash } else { '' }
            if ($liveHash -ne $expectedHash) { throw "Source changed during export: $($action.Name). Retrying without overwriting it." }
            $entry = Copy-VbaExportToSourcePath $stage $SourceRoot $bookMap[$action.Name] $sourceMap[$action.Name]
            if ($entry) { $sourceMap[$action.Name] = $entry }
            else { $sourceMap.Remove($action.Name) }
            Write-Host "src <- $($action.Name)" -ForegroundColor Cyan
        }
        if ($push.Count -gt 0) {
            $finalStage = New-VbaTemp
            try {
                Export-VbaProject $Connection.Project $finalStage -Flat:$Flat
                $bookMap = Get-VbaSnapshot $finalStage
            } finally { Remove-VbaTemp $finalStage }
        }
        Save-VbaState $StatePath $sourceMap $bookMap
    } finally {
        try { $Connection.Excel.EnableEvents = $events }
        catch { Write-Warning "No se pudo restaurar EnableEvents de Excel: $($_.Exception.Message)" }
        Remove-VbaTemp $stage
        Remove-VbaTemp $sourceStage
    }
}

function New-VbaProject([string] $Path) {
    $root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if (Test-Path -LiteralPath $root) {
        if (-not (Test-Path -LiteralPath $root -PathType Container)) {
            throw "El destino debe ser una carpeta: $root"
        }
        if (@(Get-ChildItem -LiteralPath $root -Force).Count -gt 0) {
            throw "La carpeta no esta vacia: $root. Para continuar un proyecto existente, usa dev ."
        }
    }
    $excel = $null
    $book = $null
    try {
        New-Item -ItemType Directory -Path (Join-Path $root 'excel') -Force | Out-Null
        $excel = New-Object -ComObject Excel.Application
        $book = $excel.Workbooks.Add()
        try {
            $module = $book.VBProject.VBComponents.Add(1)
            $module.Name = 'Main'
            $module.CodeModule.AddFromString("Option Explicit`r`n`r`nPublic Sub Hola()`r`n    MsgBox `"Hola desde VBA Dev`"`r`nEnd Sub")
        } catch { throw 'Cannot create VBA module. Enable Trust access to the VBA project object model in Excel Trust Center.' }
        $target = Join-Path $root ('excel\' + (Split-Path -Leaf $root) + '.xlsm')
        $book.SaveAs($target, 52)
        $book.Close($false)
        [Runtime.InteropServices.Marshal]::ReleaseComObject($book) | Out-Null
        $book = $null
        $excel.Quit()
        [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        $excel = $null
        $sourceRoot = Join-Path $root 'src'
        $null = New-CustomUiStarter $sourceRoot
        $null = Import-CustomUi $target $sourceRoot
        return $root
    } finally {
        if ($book) { $book.Close($false); [Runtime.InteropServices.Marshal]::ReleaseComObject($book) | Out-Null }
        if ($excel) { $excel.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
    }
}

function Move-VbaWorkbookToExcel([string] $Workbook, [string] $Root, [string] $ConfigPath, [string] $ConfigText) {
    $rootPath = [IO.Path]::GetFullPath($Root).TrimEnd('\')
    $original = [IO.Path]::GetFullPath($Workbook)
    if ((Split-Path -Parent $original) -ine $rootPath) { return $original }
    $directory = Join-Path $rootPath 'excel'
    $target = Join-Path $directory (Split-Path -Leaf $original)
    if (Test-Path -LiteralPath $target) { throw "Ya existe un archivo en el destino: $target. No se reemplazo ninguno." }
    # Reject open workbooks before moving; never close the user's Excel instance.
    try {
        $handle = [IO.File]::Open($original, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        $handle.Dispose()
    } catch { throw "No se puede mover el libro. Cierra Excel y vuelve a ejecutar dev .: $original. $($_.Exception.Message)" }
    New-Item -ItemType Directory -Path $directory -Force | Out-Null
    Move-Item -LiteralPath $original -Destination $target -ErrorAction Stop
    try {
        # Persist the new location before synchronization, including on unlock failures.
        Write-VbaText ($ConfigPath + '.tmp') $ConfigText
        Move-Item -LiteralPath ($ConfigPath + '.tmp') -Destination $ConfigPath -Force -ErrorAction Stop
    } catch {
        Move-Item -LiteralPath $target -Destination $original -ErrorAction Stop
        throw
    }
    Write-Host "Libro organizado: $target" -ForegroundColor Cyan
    return $target
}

function Start-VbaProject([string] $Path, [switch] $Once, [string] $SourceRoot, [switch] $Flat,
    [ValidateSet('Auto', 'Push', 'Pull')] [string] $Direction = 'Auto', [string] $Clave, [switch] $Compilar) {
    $pathInfo = Get-Item -LiteralPath $Path
    if ($pathInfo.PSIsContainer) {
        $root = $pathInfo.FullName
        $configPath = Join-Path $root '.vba\project.json'
        if (Test-Path -LiteralPath $configPath) {
            $config = [IO.File]::ReadAllText($configPath, $script:Utf8) | ConvertFrom-Json
            $workbook = [IO.Path]::GetFullPath((Join-Path $root $config.Workbook))
        } else {
            $books = @(Get-ChildItem -LiteralPath $root -File | Where-Object { $_.Extension -in '.xlsm', '.xlsb' -and $_.Name -notlike '~$*' })
            if (Test-Path -LiteralPath (Join-Path $root 'excel')) {
                $books += @(Get-ChildItem -LiteralPath (Join-Path $root 'excel') -File | Where-Object { $_.Extension -in '.xlsm', '.xlsb' -and $_.Name -notlike '~$*' })
            }
            if ($books.Count -ne 1) { throw 'Folder must contain exactly one .xlsm/.xlsb workbook, or pass the workbook path.' }
            $workbook = $books[0].FullName
        }
    } else {
        $workbook = $pathInfo.FullName
        $root = $pathInfo.DirectoryName
        $parent = Split-Path -Parent $root
        $parentConfig = Join-Path $parent '.vba\project.json'
        if (Test-Path -LiteralPath $parentConfig) {
            $saved = [IO.File]::ReadAllText($parentConfig, $script:Utf8) | ConvertFrom-Json
            if ([IO.Path]::GetFullPath((Join-Path $parent $saved.Workbook)) -ieq $workbook) { $root = $parent }
        }
    }
    if ([IO.Path]::GetExtension($workbook) -notin '.xlsm', '.xlsb') { throw 'Use an .xlsm or .xlsb workbook.' }
    $meta = Join-Path $root '.vba'
    $configPath = Join-Path $meta 'project.json'
    if (Test-Path -LiteralPath $configPath) {
        $config = [IO.File]::ReadAllText($configPath, $script:Utf8) | ConvertFrom-Json
        if ([IO.Path]::GetFullPath((Join-Path $root $config.Workbook)) -ine $workbook) { throw 'This folder is already linked to another workbook. Use one folder per project.' }
        $configuredSource = [IO.Path]::GetFullPath((Join-Path $root $config.Source))
        if ($SourceRoot -and $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($SourceRoot) -ine $configuredSource) {
            throw "This project already uses source folder: $configuredSource"
        }
        $SourceRoot = $configuredSource
        $Flat = [bool]$config.Flat
        $Backups = $false
    } else {
        $Backups = $false
    }
    if (-not $SourceRoot) { $SourceRoot = Join-Path $root 'src' }
    $SourceRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($SourceRoot)
    if (-not $SourceRoot.StartsWith($root.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Source folder must be inside the workbook project folder.'
    }
    New-Item -ItemType Directory -Path $SourceRoot -Force | Out-Null
    New-Item -ItemType Directory -Path $meta -Force | Out-Null
    if (-not $Flat) {
        foreach ($folder in @('modules', 'classes', 'forms', 'documents')) { New-Item -ItemType Directory -Path (Join-Path $SourceRoot $folder) -Force | Out-Null }
    }
    $statePath = Join-Path $meta 'state.json'
    $layoutConfig = @{
        Workbook = 'excel\' + (Split-Path -Leaf $workbook)
        Source = $SourceRoot.Substring($root.TrimEnd('\').Length + 1)
        Flat = [bool]$Flat
    } | ConvertTo-Json
    $connection = $null
    $started = $false
    $workbookClosed = $false
    $sessionLock = $null
    try {
        $sessionLock = Acquire-VbaSessionLock $meta 'dev'
        $workbook = Move-VbaWorkbookToExcel $workbook $root $configPath $layoutConfig
        $connection = Connect-VbaWorkbook $workbook -Visible:(-not $Once) -Clave $Clave
        Sync-VbaProject $connection $SourceRoot $statePath -Flat:$Flat -Backups:$Backups -Direction $Direction -Compilar:$Compilar
        Write-VbaText $configPath (@{
            Workbook = $workbook.Substring($root.TrimEnd('\').Length + 1)
            Source = $SourceRoot.Substring($root.TrimEnd('\').Length + 1)
            Flat = [bool]$Flat
            Backups = [bool]$Backups
        } | ConvertTo-Json)
        $started = $true
        if ($Once) { return }
        Write-Host "Editing: $SourceRoot`nSave files to update Excel. Ctrl+C guarda y cierra el libro.`nCerrar el libro tambien detiene la sincronizacion." -ForegroundColor Yellow
        if (-not $Compilar) { Write-Host 'Compilacion automatica desactivada. Puedes corregir el VBA mientras Excel sigue abierto; usa -Compilar para exigir compilacion.' -ForegroundColor Yellow }
        $lastSource = Get-VbaFingerprint (Read-VbaState $statePath).Source
        $lastBookWrite = (Get-Item -LiteralPath $workbook).LastWriteTimeUtc.Ticks
        $lastError = ''
        $failedSource = $null
        $failedBookWrite = $null
        $missingWorkbookChecks = 0
        while ($true) {
            Start-Sleep -Milliseconds 500
            try {
                $bookStatus = Get-VbaWorkbookStatus $connection $workbook
                if ($bookStatus -eq 'Closed') {
                    $missingWorkbookChecks++
                    if (-not (Should-StopForClosedWorkbook $missingWorkbookChecks)) { continue }
                    $workbookClosed = $true
                    Write-Host 'Libro cerrado. Sincronizacion detenida.' -ForegroundColor Yellow
                    break
                }
                $missingWorkbookChecks = 0
                if ($bookStatus -eq 'Busy') { continue }
                $currentSource = Get-VbaFingerprint (Get-VbaSnapshot $SourceRoot)
                $currentBookWrite = (Get-Item -LiteralPath $workbook).LastWriteTimeUtc.Ticks
                if ($currentSource -eq $failedSource -and $currentBookWrite -eq $failedBookWrite) { continue }
                if ($currentSource -ne $lastSource -or $currentBookWrite -ne $lastBookWrite) {
                    # Wait for the editor's save/rename sequence to settle.
                    Start-Sleep -Milliseconds 250
                    $stable = Get-VbaFingerprint (Get-VbaSnapshot $SourceRoot)
                    if ($stable -ne $currentSource) { continue }
                    Sync-VbaProject $connection $SourceRoot $statePath -Flat:$Flat -Bidirectional -Compilar:$Compilar
                    $lastSource = Get-VbaFingerprint (Read-VbaState $statePath).Source
                    $lastBookWrite = (Get-Item -LiteralPath $workbook).LastWriteTimeUtc.Ticks
                    $lastError = ''
                    $failedSource = $null
                    $failedBookWrite = $null
                }
            } catch {
                $message = $_.Exception.Message
                if ($message -ne $lastError) { Write-Warning $message; $lastError = $message }
                if ($null -ne $currentSource -and $null -ne $currentBookWrite) {
                    $failedSource = $currentSource
                    $failedBookWrite = $currentBookWrite
                }
                # Transient COM errors or partial saves must not terminate the watcher.
            }
        }
    } finally {
        if ($connection -and -not $started -and -not $workbookClosed) {
            try { $connection.Excel.Visible = $true } catch { }
            Write-Warning 'La sincronizacion inicial fallo. Excel queda abierto para revisar el proyecto y continuar trabajando.'
        }
        $closeOwnedBook = $connection -and $connection.Owned -and (-not $workbookClosed) -and (Should-CloseVbaOnExit $Once $started)
        Disconnect-VbaWorkbook $connection -Close:$closeOwnedBook -Save:$started
        Release-VbaSessionLock $sessionLock
    }
}

Export-ModuleMember -Function Start-VbaProject, Start-CustomUiProject, New-VbaProject
