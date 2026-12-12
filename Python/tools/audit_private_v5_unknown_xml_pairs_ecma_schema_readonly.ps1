# Read-only ECMA-376 Transitional XSD audit for the four private V5 worksheet XML pairs.
# All XML names and values stay on the operator's PC. Only aggregate counts are printed.
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -lt 5) { throw 'SAFETY STOP: powershell_version_unsupported' }

function Stop-Safe([string]$Code) {
    throw ("SAFETY STOP: " + $Code)
}

$privateRoot = Join-Path $HOME "Documents\DIOMIL_PRIVATE"
$workbook = Join-Path $privateRoot "DIOMIL_H10_V5_LEDGER_CANDIDATE_20261212.xlsm"
$report = Join-Path $privateRoot "DIOMIL_V5_UNRESOLVED_XML_PAIR_REVIEW_PRIVATE.csv"
$decisions = Join-Path $privateRoot "DIOMIL_V5_XML_PAIR_REVIEW_DECISIONS_PRIVATE.csv"

$expectedWorkbookSha256 = "fa1318c6be93669bbcb3c7e16a21ff0598483bb6b8d2840f7a6a0e0e2e87569a"
$expectedEcmaPart4Sha256 = "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd"
$ecmaPart4Url = "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip"
$innerSchemaZipName = "OfficeOpenXML-XMLSchema-Transitional.zip"

$downloadPath = $null
$stagingPath = $null
$outerArchive = $null
$innerArchive = $null
$workbookArchive = $null
$memory = $null
$innerStream = $null
$innerEntryStream = $null
$downloadCreated = $false
$stagingCreated = $false
$stage = "initial_preflight"
$schemaFailureSource = $null
$schemaFailureLine = 0
$schemaFailurePosition = 0
$schemaFailureMessage = $null

try {
    if (-not (Test-Path -LiteralPath $privateRoot -PathType Container)) {
        Stop-Safe "private_root_missing"
    }
    $rootItem = Get-Item -LiteralPath $privateRoot -Force
    if (($rootItem.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0 -or
        $rootItem.Name -ne "DIOMIL_PRIVATE") {
        Stop-Safe "private_root_rejected"
    }

    foreach ($required in @($workbook, $report, $decisions)) {
        if (-not (Test-Path -LiteralPath $required -PathType Leaf)) {
            Stop-Safe "required_private_input_missing"
        }
        $item = Get-Item -LiteralPath $required -Force
        if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
            Stop-Safe "private_input_reparse_point"
        }
    }

    $stage = "verify_candidate_hash_before"
    $workbookBefore = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($workbookBefore -ne $expectedWorkbookSha256) {
        Stop-Safe "candidate_hash_mismatch"
    }

    $stage = "read_private_review_inputs"
    $reportRows = @(Import-Csv -LiteralPath $report -Encoding UTF8)
    $decisionRows = @(Import-Csv -LiteralPath $decisions -Encoding UTF8)
    if ($reportRows.Count -ne 4 -or $decisionRows.Count -ne 4) {
        Stop-Safe "unexpected_private_group_count"
    }

    $expectedGroups = @{}
    $expectedTotal = 0
    foreach ($row in $reportRows) {
        if ($row.review_status -ne "NOT_CLEARED") {
            Stop-Safe "source_report_already_cleared"
        }
        if ($row.detector -notin @("email", "phone_like", "identifier_like")) {
            Stop-Safe "invalid_detector"
        }
        $count = 0
        if (-not [int]::TryParse([string]$row.matching_field_count, [ref]$count) -or $count -lt 1) {
            Stop-Safe "invalid_expected_count"
        }
        $key = ("{0}|{1}|{2}" -f $row.xml_element_name_private.ToLowerInvariant(),
            $row.xml_attribute_name_private.ToLowerInvariant(), $row.detector)
        if ($expectedGroups.ContainsKey($key)) {
            Stop-Safe "duplicate_private_group"
        }
        $expectedGroups[$key] = $count
        $expectedTotal += $count
    }
    if ($expectedTotal -ne 21) {
        Stop-Safe "unexpected_private_finding_total"
    }

    foreach ($row in $decisionRows) {
        if ($row.local_reviewer_classification -ne "UNKNOWN_REQUIRES_REVIEW" -or
            $row.clearance -ne "NOT_CLEARED") {
            Stop-Safe "unexpected_human_review_state"
        }
    }

    $stage = "load_compression_assemblies"
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $downloadPath = Join-Path $privateRoot (".ecma376-part4-" + [Guid]::NewGuid().ToString("N") + ".download")
    $stagingPath = Join-Path $privateRoot (".ecma376-xsd-" + [Guid]::NewGuid().ToString("N"))
    if ((Test-Path -LiteralPath $downloadPath) -or (Test-Path -LiteralPath $stagingPath)) {
        Stop-Safe "temporary_path_collision"
    }

    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $stage = "download_official_ecma_archive"
    Invoke-WebRequest -Uri $ecmaPart4Url -OutFile $downloadPath -UseBasicParsing
    $downloadCreated = $true
    $ecmaHash = (Get-FileHash -LiteralPath $downloadPath -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($ecmaHash -ne $expectedEcmaPart4Sha256) {
        Stop-Safe "official_ecma_archive_hash_mismatch"
    }

    [void][System.IO.Directory]::CreateDirectory($stagingPath)
    $stagingCreated = $true
    $stage = "open_official_ecma_archive"
    $outerArchive = [System.IO.Compression.ZipFile]::OpenRead($downloadPath)
    $innerMatches = @($outerArchive.Entries | Where-Object {
        [System.IO.Path]::GetFileName($_.FullName) -eq $innerSchemaZipName
    })
    if ($innerMatches.Count -ne 1) {
        Stop-Safe "transitional_schema_archive_missing_or_ambiguous"
    }

    $memory = New-Object System.IO.MemoryStream
    $stage = "open_embedded_transitional_schema_archive"
    $innerEntryStream = $innerMatches[0].Open()
    $innerEntryStream.CopyTo($memory)
    $innerEntryStream.Dispose()
    $innerEntryStream = $null
    $memory.Position = 0
    $stage = "read_embedded_transitional_schema_archive"
    $innerArchive = [System.IO.Compression.ZipArchive]::new($memory, [System.IO.Compression.ZipArchiveMode]::Read, $false)

    $schemaNames = @{}
    foreach ($entry in $innerArchive.Entries) {
        if (-not $entry.FullName.EndsWith('.xsd', [StringComparison]::OrdinalIgnoreCase)) {
            continue
        }
        $relative = $entry.FullName.Replace([string][char]92, '/')
        $segments = @($relative.Split('/'))
        if ([string]::IsNullOrWhiteSpace($relative) -or $relative.StartsWith('/') -or
            $relative.Contains(':') -or ($segments -contains '..') -or
            ($segments -contains '.') -or $schemaNames.ContainsKey($relative)) {
            Stop-Safe 'unsafe_or_duplicate_schema_member'
        }
        $schemaNames[$relative] = $true
        $target = Join-Path $stagingPath ($relative.Replace('/', [System.IO.Path]::DirectorySeparatorChar))
        $targetDirectory = Split-Path -Parent $target
        [void][System.IO.Directory]::CreateDirectory($targetDirectory)
        $stage = "extract_verified_schema_members"
        $inputStream = $entry.Open()
        $outputStream = [System.IO.File]::Open($target, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        try {
            $inputStream.CopyTo($outputStream)
        }
        finally {
            $outputStream.Dispose()
            $inputStream.Dispose()
        }
    }
    $allSchemaFiles = @(Get-ChildItem -LiteralPath $stagingPath -Filter "*.xsd" -File -Recurse)
    if ($allSchemaFiles.Count -lt 20 -or @($allSchemaFiles | Where-Object { $_.Name -eq "sml.xsd" }).Count -ne 1) {
        Stop-Safe "incomplete_transitional_schema_set"
    }
    # Only the SpreadsheetML schema and its explicit DrawingML dependencies are compiled.
    $requiredSchemaNames = @(
        "sml.xsd", "dml-spreadsheetDrawing.xsd", "shared-relationshipReference.xsd",
        "shared-commonSimpleTypes.xsd", "dml-main.xsd", "dml-diagram.xsd",
        "dml-chart.xsd", "dml-chartDrawing.xsd", "dml-picture.xsd", "dml-lockedCanvas.xsd"
    )
    $schemaFiles = @($allSchemaFiles | Where-Object { $requiredSchemaNames -contains $_.Name })
    if ($schemaFiles.Count -ne $requiredSchemaNames.Count) {
        Stop-Safe "required_spreadsheet_schema_dependency_missing_or_ambiguous"
    }

    # Refuse schemaLocation paths that escape the pinned, locally extracted XSD set.
    $nameTable = New-Object System.Xml.NameTable
    $ns = New-Object System.Xml.XmlNamespaceManager -ArgumentList $nameTable
    $stage = "inspect_schema_dependency_declarations"
    $ns.AddNamespace("xsd", "http://www.w3.org/2001/XMLSchema")
    foreach ($schemaFile in $schemaFiles) {
        $schemaDoc = New-Object System.Xml.XmlDocument
        $schemaDoc.XmlResolver = $null
        $stage = "parse_schema_documents"
        $schemaDoc.Load($schemaFile.FullName)
        $dependencies = $schemaDoc.SelectNodes("//xsd:import[@schemaLocation] | //xsd:include[@schemaLocation] | //xsd:redefine[@schemaLocation]", $ns)
        foreach ($dependency in $dependencies) {
            $location = $dependency.GetAttribute("schemaLocation")
            if ([System.IO.Path]::IsPathRooted($location) -or $location.Contains([string][char]92) -or
                $location -match "^[A-Za-z][A-Za-z0-9+.-]*:" -or
                (@($location.Replace([string][char]92, '/').Split('/')) -contains '..')) {
                Stop-Safe "external_or_escaping_schema_dependency"
            }
            $resolvedDependency = [System.IO.Path]::GetFullPath((Join-Path $schemaFile.DirectoryName $location))
            $stagingPrefix = [System.IO.Path]::GetFullPath($stagingPath) + [System.IO.Path]::DirectorySeparatorChar
            if (-not $resolvedDependency.StartsWith($stagingPrefix, [StringComparison]::OrdinalIgnoreCase) -or
                -not (Test-Path -LiteralPath $resolvedDependency -PathType Leaf)) {
                Stop-Safe "schema_dependency_missing_or_escaping"
            }
        }
    }

    $stage = "create_schema_set"
    $schemaSet = New-Object System.Xml.Schema.XmlSchemaSet
    $schemaSet.XmlResolver = New-Object System.Xml.XmlUrlResolver
    # Add only the SpreadsheetML root. XmlSchemaSet resolves its imports recursively
    # through the preflight-checked local schemaLocation files. Adding every imported
    # dependency again duplicates schemas already loaded by the resolver and can raise
    # XmlSchemaException during Add().
    $rootSchema = @($schemaFiles | Where-Object { $_.Name -eq "sml.xsd" })
    if ($rootSchema.Count -ne 1) {
        Stop-Safe "spreadsheet_root_schema_missing_or_ambiguous"
    }
    # XmlSchemaSet.Add(targetNamespace, schemaUri) treats a null targetNamespace
    # as the empty namespace. sml.xsd is explicitly the SpreadsheetML namespace,
    # so pass that namespace rather than null.
    $spreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    $rootSchemaDocument = New-Object System.Xml.XmlDocument
    $rootSchemaDocument.XmlResolver = $null
    $rootSchemaDocument.Load($rootSchema[0].FullName)
    $declaredRootNamespace = [string]$rootSchemaDocument.DocumentElement.GetAttribute("targetNamespace")
    if ($declaredRootNamespace -cne $spreadsheetNamespace) {
        Stop-Safe "spreadsheet_root_schema_target_namespace_mismatch"
    }
    $stage = "add_spreadsheet_root_schema"
    try {
        [void]$schemaSet.Add($spreadsheetNamespace, $rootSchema[0].FullName)
    }
    catch {
        # At this point only public ECMA XSD files have been read; the private
        # workbook package has not been opened. Capture schema-only diagnostics.
        $schemaException = $_.Exception
        while ($null -ne $schemaException.InnerException) {
            $schemaException = $schemaException.InnerException
        }
        if ($schemaException -is [System.Xml.Schema.XmlSchemaException]) {
            if (-not [string]::IsNullOrWhiteSpace($schemaException.SourceUri)) {
                try {
                    $schemaFailureSource = [System.IO.Path]::GetFileName(([Uri]$schemaException.SourceUri).LocalPath)
                }
                catch {
                    $schemaFailureSource = "SOURCE_URI_UNAVAILABLE"
                }
            }
            $schemaFailureLine = [int]$schemaException.LineNumber
            $schemaFailurePosition = [int]$schemaException.LinePosition
            $schemaFailureMessage = [string]$schemaException.Message
            foreach ($localPath in @($stagingPath, $privateRoot)) {
                if (-not [string]::IsNullOrEmpty($localPath)) {
                    $schemaFailureMessage = $schemaFailureMessage.Replace($localPath, "[LOCAL_PATH]")
                }
            }
        }
        throw
    }
    $stage = "compile_transitional_schema_set"
    $schemaSet.Compile()
    if ($schemaSet.Count -lt $requiredSchemaNames.Count) {
        Stop-Safe "transitional_schema_dependency_closure_incomplete"
    }

    $detectors = @{
        email = [regex]::new('(?i)\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b')
        phone_like = [regex]::new('(?<!\d)(?:\+\d[\d .()/-]{6,}\d|\d{2,4}[ .()/-]\d{2,4}[ .()/-]\d{2,6})(?!\d)')
        identifier_like = [regex]::new('(?<!\d)(?:\d{9}|\d{11})(?!\d)')
    }
    $observed = @{}
    foreach ($key in $expectedGroups.Keys) { $observed[$key] = 0 }

    $declaredValid = 0
    $declaredInvalid = 0
    $declaredValidityUnknown = 0
    $notDeclaredOrWildcard = 0
    $schemaInfoUnavailable = 0
    $worksheetSchemaErrors = 0
    $worksheetCount = 0
    # Keep validation diagnostics aggregate-only. Never print messages, XML names,
    # namespace URIs, source paths, or matched attribute values.
    $validationStats = @{
        error_events = 0
        warning_events = 0
        source_attribute = 0
        source_element = 0
        source_other_or_null = 0
        matched_attribute_source = 0
    }
$msXlsxAppendixNamespaces = [ordered]@{
        "MSXLSX_01" = "http://schemas.microsoft.com/office/excel/2006/main"
        "MSXLSX_02" = "http://schemas.microsoft.com/office/drawing/2010/slicer"
        "MSXLSX_03" = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
        "MSXLSX_04" = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        "MSXLSX_05" = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
        "MSXLSX_06" = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac"
        "MSXLSX_07" = "http://schemas.microsoft.com/office/drawing/2012/timeslicer"
        "MSXLSX_08" = "http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing"
        "MSXLSX_09" = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
        "MSXLSX_10" = "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main"
        "MSXLSX_11" = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main"
        "MSXLSX_12" = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"
        "MSXLSX_13" = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision9"
        "MSXLSX_14" = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6"
        "MSXLSX_15" = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
        "MSXLSX_16" = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
        "MSXLSX_17" = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"
        "MSXLSX_18" = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision5"
        "MSXLSX_19" = "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout"
        "MSXLSX_20" = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"
        "MSXLSX_21" = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
        "MSXLSX_22" = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"
        "MSXLSX_23" = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
        "MSXLSX_24" = "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main"
        "MSXLSX_25" = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"
        "MSXLSX_26" = "http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews"
        "MSXLSX_27" = "http://schemas.microsoft.com/office/spreadsheetml/2019/extlinksprops"
        "MSXLSX_28" = "http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage"
        "MSXLSX_29" = "http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020"
        "MSXLSX_30" = "http://schemas.microsoft.com/office/spreadsheetml/2020/threadedcomments2"
        "MSXLSX_31" = "http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh"
        "MSXLSX_32" = "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo"
        "MSXLSX_33" = "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData"
        "MSXLSX_34" = "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021"
        "MSXLSX_35" = "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel"
        "MSXLSX_36" = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"
        "MSXLSX_37" = "http://schemas.microsoft.com/office/spreadsheetml/2023/msForms"
        "MSXLSX_38" = "http://schemas.microsoft.com/office/spreadsheetml/2023/externalCodeService"
        "MSXLSX_39" = "http://schemas.microsoft.com/office/spreadsheetml/2023/python"
        "MSXLSX_40" = "http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation"
        "MSXLSX_41" = "http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh"
        "MSXLSX_42" = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion"
        "MSXLSX_43" = "http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons"
        "MSXLSX_44" = "http://schemas.microsoft.com/office/spreadsheetml/2025/externalCodeService2"
        "MSXLSX_45" = "http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource"
    }
    $msXlsxAppendixNamespaceStats = @{}
    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) { $msXlsxAppendixNamespaceStats[$namespaceCode] = 0 }
    $msXlsxAppendixNamespaceUnmatched = 0
    # Match the single observed Microsoft extension namespace against its published
    # MS-XLSX semantics. Only aggregate counts leave this process.
    $revisionUidStats = @{
        namespace_total = 0
        uid_attribute = 0
        non_uid_attribute = 0
        uid_on_data_validation = 0
        uid_on_other_context = 0
        uid_guid_lexical_valid = 0
        uid_guid_lexical_invalid = 0
        uid_phone_like = 0
        uid_identifier_like = 0
        uid_email_like = 0
    }
    $revisionNamespace = [string]$msXlsxAppendixNamespaces["MSXLSX_15"]
    $dataValidationNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    $stGuidPattern = [regex]::new('^[{][0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}[}]$')
    $matchedNamespaceStats = @{
        empty = 0
        spreadsheetml = 0
        openxml_standard_other = 0
        microsoft_office_extension = 0
        other = 0
    }

    $stage = "open_candidate_package_readonly"
    $workbookArchive = [System.IO.Compression.ZipFile]::OpenRead($workbook)
    $worksheetEntries = @($workbookArchive.Entries | Where-Object {
        $_.FullName -match '^xl/worksheets/[^/]+\.xml$'
    })
    if ($worksheetEntries.Count -eq 0) {
        Stop-Safe "worksheet_parts_missing"
    }

    foreach ($entry in $worksheetEntries) {
        $worksheetCount++
        $entryStream = $entry.Open()
        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $stage = "create_worksheet_xml_reader"
        $reader = [System.Xml.XmlReader]::Create($entryStream, $settings)
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.Schemas = $schemaSet
        try {
            $stage = "parse_worksheet_xml"
            $document.Load($reader)
        }
        finally {
            $reader.Dispose()
            $entryStream.Dispose()
        }

        $validationEvents = New-Object 'System.Collections.Generic.List[bool]'
        $handler = [System.Xml.Schema.ValidationEventHandler]{
            param($sender, $eventArgs)
            if ($eventArgs.Severity -eq [System.Xml.Schema.XmlSeverityType]::Error) {
                $validationEvents.Add($true)
                $validationStats["error_events"] = [int]$validationStats["error_events"] + 1
                $sourceObject = $eventArgs.Exception.SourceObject
                if ($sourceObject -is [System.Xml.XmlAttribute]) {
                    $validationStats["source_attribute"] = [int]$validationStats["source_attribute"] + 1
                    $sourceKey = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "phone_like")
                    $sourceKeyEmail = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "email")
                    $sourceKeyIdentifier = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "identifier_like")
                    if ($expectedGroups.ContainsKey($sourceKey) -or
                        $expectedGroups.ContainsKey($sourceKeyEmail) -or
                        $expectedGroups.ContainsKey($sourceKeyIdentifier)) {
                        $validationStats["matched_attribute_source"] = [int]$validationStats["matched_attribute_source"] + 1
                    }
                }
                elseif ($sourceObject -is [System.Xml.XmlElement]) {
                    $validationStats["source_element"] = [int]$validationStats["source_element"] + 1
                }
                else {
                    $validationStats["source_other_or_null"] = [int]$validationStats["source_other_or_null"] + 1
                }
            }
            else {
                $validationStats["warning_events"] = [int]$validationStats["warning_events"] + 1
            }
        }
        $stage = "validate_worksheet_against_ecma_schema"
        $document.Validate($handler)
        if ($validationEvents.Count -gt 0) {
            $worksheetSchemaErrors++
        }

        foreach ($element in $document.SelectNodes("//*")) {
            foreach ($attribute in $element.Attributes) {
                if (-not $attribute.Specified) { continue }
                foreach ($rule in @("email", "phone_like", "identifier_like")) {
                    if (-not $detectors[$rule].IsMatch($attribute.Value)) { continue }
                    $key = ("{0}|{1}|{2}" -f $element.LocalName.ToLowerInvariant(),
                        $attribute.LocalName.ToLowerInvariant(), $rule)
                    if (-not $expectedGroups.ContainsKey($key)) { continue }

                    $observed[$key]++
                    $attributeNamespace = [string]$attribute.NamespaceURI
                    $matchedPublishedNamespace = $false
                    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
                        if ($attributeNamespace -ceq [string]$msXlsxAppendixNamespaces[$namespaceCode]) {
                            $msXlsxAppendixNamespaceStats[$namespaceCode] = [int]$msXlsxAppendixNamespaceStats[$namespaceCode] + 1
                            $matchedPublishedNamespace = $true
                            break
                        }
                    }
                    if (-not $matchedPublishedNamespace) {
                        $msXlsxAppendixNamespaceUnmatched++
                    }
                    if ($attributeNamespace -ceq $revisionNamespace) {
                        $revisionUidStats["namespace_total"] = [int]$revisionUidStats["namespace_total"] + 1
                        if ($attribute.LocalName -ceq "uid") {
                            $revisionUidStats["uid_attribute"] = [int]$revisionUidStats["uid_attribute"] + 1
                            if ($element.LocalName -ceq "dataValidation" -and
                                $element.NamespaceURI -ceq $dataValidationNamespace) {
                                $revisionUidStats["uid_on_data_validation"] = [int]$revisionUidStats["uid_on_data_validation"] + 1
                            }
                            else {
                                $revisionUidStats["uid_on_other_context"] = [int]$revisionUidStats["uid_on_other_context"] + 1
                            }
                            if ($stGuidPattern.IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_guid_lexical_valid"] = [int]$revisionUidStats["uid_guid_lexical_valid"] + 1
                            }
                            else {
                                $revisionUidStats["uid_guid_lexical_invalid"] = [int]$revisionUidStats["uid_guid_lexical_invalid"] + 1
                            }
                            if ($detectors["phone_like"].IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_phone_like"] = [int]$revisionUidStats["uid_phone_like"] + 1
                            }
                            if ($detectors["identifier_like"].IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_identifier_like"] = [int]$revisionUidStats["uid_identifier_like"] + 1
                            }
                            if ($detectors["email"].IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_email_like"] = [int]$revisionUidStats["uid_email_like"] + 1
                            }
                        }
                        else {
                            $revisionUidStats["non_uid_attribute"] = [int]$revisionUidStats["non_uid_attribute"] + 1
                        }
                    }
                    if ([string]::IsNullOrEmpty($attributeNamespace)) {
                        $matchedNamespaceStats["empty"] = [int]$matchedNamespaceStats["empty"] + 1
                    }
                    elseif ($attributeNamespace -ceq "http://schemas.openxmlformats.org/spreadsheetml/2006/main") {
                        $matchedNamespaceStats["spreadsheetml"] = [int]$matchedNamespaceStats["spreadsheetml"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.openxmlformats.org/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["openxml_standard_other"] = [int]$matchedNamespaceStats["openxml_standard_other"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.microsoft.com/office/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["microsoft_office_extension"] = [int]$matchedNamespaceStats["microsoft_office_extension"] + 1
                    }
                    else {
                        $matchedNamespaceStats["other"] = [int]$matchedNamespaceStats["other"] + 1
                    }
                    try {
                        $stage = "inspect_matched_attribute_schema_info"
                        $info = $attribute.SchemaInfo
                    }
                    catch {
                        $info = $null
                    }
                    if ($null -eq $info) {
                        $schemaInfoUnavailable++
                    }
                    elseif ($null -eq $info.SchemaAttribute) {
                        $notDeclaredOrWildcard++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Valid) {
                        $declaredValid++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Invalid) {
                        $declaredInvalid++
                    }
                    else {
                        $declaredValidityUnknown++
                    }
                }
            }
        }
    }

    $observedTotal = 0
    foreach ($key in $expectedGroups.Keys) {
        if ($observed[$key] -ne $expectedGroups[$key]) {
            Stop-Safe "candidate_pair_count_reconciliation_failed"
        }
        $observedTotal += $observed[$key]
    }
    if ($observedTotal -ne 21) {
        Stop-Safe "candidate_field_total_reconciliation_failed"
    }

    $stage = "verify_candidate_hash_after"
    $workbookAfter = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($workbookAfter -ne $workbookBefore) {
        Stop-Safe "candidate_hash_changed"
    }

    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=COMPLETE"
    Write-Output "ECMA376_PART4_ARCHIVE_SHA256=VERIFIED"
    Write-Output ("TRANSITIONAL_XSD_FILES_PREFLIGHTED=" + $schemaFiles.Count)
    Write-Output ("TRANSITIONAL_XSD_SCHEMAS_RESOLVED=" + $schemaSet.Count)
    Write-Output ("WORKSHEET_PARTS_READONLY=" + $worksheetCount)
    Write-Output "MATCHED_FIELDS=21"
    Write-Output ("ECMA_SCHEMA_DECLARED_AND_VALID=" + $declaredValid)
    Write-Output ("ECMA_SCHEMA_DECLARED_BUT_VALUE_INVALID=" + $declaredInvalid)
    Write-Output ("ECMA_SCHEMA_DECLARED_VALIDITY_UNKNOWN=" + $declaredValidityUnknown)
    Write-Output ("NO_DECLARATION_OR_WILDCARD=" + $notDeclaredOrWildcard)
    Write-Output ("SCHEMA_INFO_UNAVAILABLE=" + $schemaInfoUnavailable)
    Write-Output ("WORKSHEETS_WITH_SCHEMA_ERRORS=" + $worksheetSchemaErrors)
    Write-Output ("SCHEMA_VALIDATION_ERROR_EVENTS_TOTAL=" + $validationStats["error_events"])
    Write-Output ("SCHEMA_VALIDATION_WARNING_EVENTS_TOTAL=" + $validationStats["warning_events"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ATTRIBUTE=" + $validationStats["source_attribute"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ELEMENT=" + $validationStats["source_element"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_OTHER_OR_NULL=" + $validationStats["source_other_or_null"])
    Write-Output ("SCHEMA_VALIDATION_ERRORS_ON_MATCHED_ATTRIBUTES=" + $validationStats["matched_attribute_source"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_EMPTY=" + $matchedNamespaceStats["empty"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_SPREADSHEETML=" + $matchedNamespaceStats["spreadsheetml"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OPENXML_STANDARD_OTHER=" + $matchedNamespaceStats["openxml_standard_other"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_MICROSOFT_OFFICE_EXTENSION=" + $matchedNamespaceStats["microsoft_office_extension"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OTHER=" + $matchedNamespaceStats["other"])
    $publishedNamespaceTotal = 0
    $publishedNamespaceGroups = 0
    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
        $namespaceCount = [int]$msXlsxAppendixNamespaceStats[$namespaceCode]
        $publishedNamespaceTotal += $namespaceCount
        if ($namespaceCount -gt 0) {
            $publishedNamespaceGroups++
            Write-Output ("MATCHED_" + $namespaceCode + "=" + $namespaceCount)
        }
    }
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_MATCHES=" + $publishedNamespaceTotal)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_GROUPS=" + $publishedNamespaceGroups)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_UNMATCHED=" + $msXlsxAppendixNamespaceUnmatched)
    Write-Output ("MSXLSX15_REVISION_NAMESPACE_MATCHES=" + $revisionUidStats["namespace_total"])
    Write-Output ("MSXLSX15_UID_ATTRIBUTE_MATCHES=" + $revisionUidStats["uid_attribute"])
    Write-Output ("MSXLSX15_NON_UID_ATTRIBUTE_MATCHES=" + $revisionUidStats["non_uid_attribute"])
    Write-Output ("MSXLSX15_UID_ON_CT_DATAVALIDATION=" + $revisionUidStats["uid_on_data_validation"])
    Write-Output ("MSXLSX15_UID_ON_OTHER_CONTEXT=" + $revisionUidStats["uid_on_other_context"])
    Write-Output ("MSXLSX15_UID_ST_GUID_LEXICAL_VALID=" + $revisionUidStats["uid_guid_lexical_valid"])
    Write-Output ("MSXLSX15_UID_ST_GUID_LEXICAL_INVALID=" + $revisionUidStats["uid_guid_lexical_invalid"])
    Write-Output ("MSXLSX15_UID_PHONE_LIKE_DETECTOR_MATCHES=" + $revisionUidStats["uid_phone_like"])
    Write-Output ("MSXLSX15_UID_IDENTIFIER_LIKE_DETECTOR_MATCHES=" + $revisionUidStats["uid_identifier_like"])
    Write-Output ("MSXLSX15_UID_EMAIL_DETECTOR_MATCHES=" + $revisionUidStats["uid_email_like"])
    Write-Output "ALL_FINDINGS_REMAIN_NOT_CLEARED=YES"
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "SOURCE_HASH_UNCHANGED=YES"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
}
catch {
    $caughtException = $_.Exception
    $message = $caughtException.Message
    $rootException = $caughtException
    while ($null -ne $rootException.InnerException) {
        $rootException = $rootException.InnerException
    }
    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=SAFETY_STOP"
    Write-Output ("FAILURE_STAGE=" + $stage)
    Write-Output ("EXCEPTION_CLASS=" + $caughtException.GetType().Name)
    if ($rootException.GetType().Name -ne $caughtException.GetType().Name) {
        Write-Output ("ROOT_CAUSE_CLASS=" + $rootException.GetType().Name)
    }
    if ($null -ne $schemaFailureMessage) {
        Write-Output "SCHEMA_DIAGNOSTIC_SCOPE=PUBLIC_ECMA_XSD_ONLY"
        Write-Output ("SCHEMA_FAILURE_SOURCE_FILE=" + $schemaFailureSource)
        Write-Output ("SCHEMA_FAILURE_LINE=" + $schemaFailureLine)
        Write-Output ("SCHEMA_FAILURE_POSITION=" + $schemaFailurePosition)
        Write-Output ("SCHEMA_FAILURE_MESSAGE=" + $schemaFailureMessage)
    }
    if ($message -like "SAFETY STOP:*") {
        Write-Output ("REASON_CODE=" + $message.Substring("SAFETY STOP: ".Length))
    }
    else {
        Write-Output "REASON_CODE=UNEXPECTED_METHOD_OR_RUNTIME_FAILURE"
    }
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
    exit 2
}
finally {
    if ($null -ne $workbookArchive) { $workbookArchive.Dispose() }
    if ($null -ne $innerArchive) { $innerArchive.Dispose() }
    if ($null -ne $memory) { $memory.Dispose() }
    if ($null -ne $outerArchive) { $outerArchive.Dispose() }
    if ($null -ne $innerEntryStream) { $innerEntryStream.Dispose() }
    if ($downloadCreated -and $null -ne $downloadPath -and (Test-Path -LiteralPath $downloadPath)) {
        Remove-Item -LiteralPath $downloadPath -Force
    }
    if ($stagingCreated -and $null -ne $stagingPath -and (Test-Path -LiteralPath $stagingPath)) {
        Remove-Item -LiteralPath $stagingPath -Recurse -Force
    }
}
)
    $matchedNamespaceStats = @{
        empty = 0
        spreadsheetml = 0
        openxml_standard_other = 0
        microsoft_office_extension = 0
        other = 0
    }

    $stage = "open_candidate_package_readonly"
    $workbookArchive = [System.IO.Compression.ZipFile]::OpenRead($workbook)
    $worksheetEntries = @($workbookArchive.Entries | Where-Object {
        $_.FullName -match '^xl/worksheets/[^/]+\.xml$'
    })
    if ($worksheetEntries.Count -eq 0) {
        Stop-Safe "worksheet_parts_missing"
    }

    foreach ($entry in $worksheetEntries) {
        $worksheetCount++
        $entryStream = $entry.Open()
        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $stage = "create_worksheet_xml_reader"
        $reader = [System.Xml.XmlReader]::Create($entryStream, $settings)
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.Schemas = $schemaSet
        try {
            $stage = "parse_worksheet_xml"
            $document.Load($reader)
        }
        finally {
            $reader.Dispose()
            $entryStream.Dispose()
        }

        $validationEvents = New-Object 'System.Collections.Generic.List[bool]'
        $handler = [System.Xml.Schema.ValidationEventHandler]{
            param($sender, $eventArgs)
            if ($eventArgs.Severity -eq [System.Xml.Schema.XmlSeverityType]::Error) {
                $validationEvents.Add($true)
                $validationStats["error_events"] = [int]$validationStats["error_events"] + 1
                $sourceObject = $eventArgs.Exception.SourceObject
                if ($sourceObject -is [System.Xml.XmlAttribute]) {
                    $validationStats["source_attribute"] = [int]$validationStats["source_attribute"] + 1
                    $sourceKey = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "phone_like")
                    $sourceKeyEmail = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "email")
                    $sourceKeyIdentifier = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "identifier_like")
                    if ($expectedGroups.ContainsKey($sourceKey) -or
                        $expectedGroups.ContainsKey($sourceKeyEmail) -or
                        $expectedGroups.ContainsKey($sourceKeyIdentifier)) {
                        $validationStats["matched_attribute_source"] = [int]$validationStats["matched_attribute_source"] + 1
                    }
                }
                elseif ($sourceObject -is [System.Xml.XmlElement]) {
                    $validationStats["source_element"] = [int]$validationStats["source_element"] + 1
                }
                else {
                    $validationStats["source_other_or_null"] = [int]$validationStats["source_other_or_null"] + 1
                }
            }
            else {
                $validationStats["warning_events"] = [int]$validationStats["warning_events"] + 1
            }
        }
        $stage = "validate_worksheet_against_ecma_schema"
        $document.Validate($handler)
        if ($validationEvents.Count -gt 0) {
            $worksheetSchemaErrors++
        }

        foreach ($element in $document.SelectNodes("//*")) {
            foreach ($attribute in $element.Attributes) {
                if (-not $attribute.Specified) { continue }
                foreach ($rule in @("email", "phone_like", "identifier_like")) {
                    if (-not $detectors[$rule].IsMatch($attribute.Value)) { continue }
                    $key = ("{0}|{1}|{2}" -f $element.LocalName.ToLowerInvariant(),
                        $attribute.LocalName.ToLowerInvariant(), $rule)
                    if (-not $expectedGroups.ContainsKey($key)) { continue }

                    $observed[$key]++
                    $attributeNamespace = [string]$attribute.NamespaceURI
                    $matchedPublishedNamespace = $false
                    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
                        if ($attributeNamespace -ceq [string]$msXlsxAppendixNamespaces[$namespaceCode]) {
                            $msXlsxAppendixNamespaceStats[$namespaceCode] = [int]$msXlsxAppendixNamespaceStats[$namespaceCode] + 1
                            $matchedPublishedNamespace = $true
                            break
                        }
                    }
                    if (-not $matchedPublishedNamespace) {
                        $msXlsxAppendixNamespaceUnmatched++
                    }
                    if ([string]::IsNullOrEmpty($attributeNamespace)) {
                        $matchedNamespaceStats["empty"] = [int]$matchedNamespaceStats["empty"] + 1
                    }
                    elseif ($attributeNamespace -ceq "http://schemas.openxmlformats.org/spreadsheetml/2006/main") {
                        $matchedNamespaceStats["spreadsheetml"] = [int]$matchedNamespaceStats["spreadsheetml"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.openxmlformats.org/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["openxml_standard_other"] = [int]$matchedNamespaceStats["openxml_standard_other"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.microsoft.com/office/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["microsoft_office_extension"] = [int]$matchedNamespaceStats["microsoft_office_extension"] + 1
                    }
                    else {
                        $matchedNamespaceStats["other"] = [int]$matchedNamespaceStats["other"] + 1
                    }
                    try {
                        $stage = "inspect_matched_attribute_schema_info"
                        $info = $attribute.SchemaInfo
                    }
                    catch {
                        $info = $null
                    }
                    if ($null -eq $info) {
                        $schemaInfoUnavailable++
                    }
                    elseif ($null -eq $info.SchemaAttribute) {
                        $notDeclaredOrWildcard++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Valid) {
                        $declaredValid++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Invalid) {
                        $declaredInvalid++
                    }
                    else {
                        $declaredValidityUnknown++
                    }
                }
            }
        }
    }

    $observedTotal = 0
    foreach ($key in $expectedGroups.Keys) {
        if ($observed[$key] -ne $expectedGroups[$key]) {
            Stop-Safe "candidate_pair_count_reconciliation_failed"
        }
        $observedTotal += $observed[$key]
    }
    if ($observedTotal -ne 21) {
        Stop-Safe "candidate_field_total_reconciliation_failed"
    }

    $stage = "verify_candidate_hash_after"
    $workbookAfter = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($workbookAfter -ne $workbookBefore) {
        Stop-Safe "candidate_hash_changed"
    }

    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=COMPLETE"
    Write-Output "ECMA376_PART4_ARCHIVE_SHA256=VERIFIED"
    Write-Output ("TRANSITIONAL_XSD_FILES_PREFLIGHTED=" + $schemaFiles.Count)
    Write-Output ("TRANSITIONAL_XSD_SCHEMAS_RESOLVED=" + $schemaSet.Count)
    Write-Output ("WORKSHEET_PARTS_READONLY=" + $worksheetCount)
    Write-Output "MATCHED_FIELDS=21"
    Write-Output ("ECMA_SCHEMA_DECLARED_AND_VALID=" + $declaredValid)
    Write-Output ("ECMA_SCHEMA_DECLARED_BUT_VALUE_INVALID=" + $declaredInvalid)
    Write-Output ("ECMA_SCHEMA_DECLARED_VALIDITY_UNKNOWN=" + $declaredValidityUnknown)
    Write-Output ("NO_DECLARATION_OR_WILDCARD=" + $notDeclaredOrWildcard)
    Write-Output ("SCHEMA_INFO_UNAVAILABLE=" + $schemaInfoUnavailable)
    Write-Output ("WORKSHEETS_WITH_SCHEMA_ERRORS=" + $worksheetSchemaErrors)
    Write-Output ("SCHEMA_VALIDATION_ERROR_EVENTS_TOTAL=" + $validationStats["error_events"])
    Write-Output ("SCHEMA_VALIDATION_WARNING_EVENTS_TOTAL=" + $validationStats["warning_events"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ATTRIBUTE=" + $validationStats["source_attribute"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ELEMENT=" + $validationStats["source_element"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_OTHER_OR_NULL=" + $validationStats["source_other_or_null"])
    Write-Output ("SCHEMA_VALIDATION_ERRORS_ON_MATCHED_ATTRIBUTES=" + $validationStats["matched_attribute_source"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_EMPTY=" + $matchedNamespaceStats["empty"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_SPREADSHEETML=" + $matchedNamespaceStats["spreadsheetml"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OPENXML_STANDARD_OTHER=" + $matchedNamespaceStats["openxml_standard_other"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_MICROSOFT_OFFICE_EXTENSION=" + $matchedNamespaceStats["microsoft_office_extension"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OTHER=" + $matchedNamespaceStats["other"])
    $publishedNamespaceTotal = 0
    $publishedNamespaceGroups = 0
    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
        $namespaceCount = [int]$msXlsxAppendixNamespaceStats[$namespaceCode]
        $publishedNamespaceTotal += $namespaceCount
        if ($namespaceCount -gt 0) {
            $publishedNamespaceGroups++
            Write-Output ("MATCHED_" + $namespaceCode + "=" + $namespaceCount)
        }
    }
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_MATCHES=" + $publishedNamespaceTotal)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_GROUPS=" + $publishedNamespaceGroups)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_UNMATCHED=" + $msXlsxAppendixNamespaceUnmatched)
    Write-Output "ALL_FINDINGS_REMAIN_NOT_CLEARED=YES"
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "SOURCE_HASH_UNCHANGED=YES"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
}
catch {
    $caughtException = $_.Exception
    $message = $caughtException.Message
    $rootException = $caughtException
    while ($null -ne $rootException.InnerException) {
        $rootException = $rootException.InnerException
    }
    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=SAFETY_STOP"
    Write-Output ("FAILURE_STAGE=" + $stage)
    Write-Output ("EXCEPTION_CLASS=" + $caughtException.GetType().Name)
    if ($rootException.GetType().Name -ne $caughtException.GetType().Name) {
        Write-Output ("ROOT_CAUSE_CLASS=" + $rootException.GetType().Name)
    }
    if ($null -ne $schemaFailureMessage) {
        Write-Output "SCHEMA_DIAGNOSTIC_SCOPE=PUBLIC_ECMA_XSD_ONLY"
        Write-Output ("SCHEMA_FAILURE_SOURCE_FILE=" + $schemaFailureSource)
        Write-Output ("SCHEMA_FAILURE_LINE=" + $schemaFailureLine)
        Write-Output ("SCHEMA_FAILURE_POSITION=" + $schemaFailurePosition)
        Write-Output ("SCHEMA_FAILURE_MESSAGE=" + $schemaFailureMessage)
    }
    if ($message -like "SAFETY STOP:*") {
        Write-Output ("REASON_CODE=" + $message.Substring("SAFETY STOP: ".Length))
    }
    else {
        Write-Output "REASON_CODE=UNEXPECTED_METHOD_OR_RUNTIME_FAILURE"
    }
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
    exit 2
}
finally {
    if ($null -ne $workbookArchive) { $workbookArchive.Dispose() }
    if ($null -ne $innerArchive) { $innerArchive.Dispose() }
    if ($null -ne $memory) { $memory.Dispose() }
    if ($null -ne $outerArchive) { $outerArchive.Dispose() }
    if ($null -ne $innerEntryStream) { $innerEntryStream.Dispose() }
    if ($downloadCreated -and $null -ne $downloadPath -and (Test-Path -LiteralPath $downloadPath)) {
        Remove-Item -LiteralPath $downloadPath -Force
    }
    if ($stagingCreated -and $null -ne $stagingPath -and (Test-Path -LiteralPath $stagingPath)) {
        Remove-Item -LiteralPath $stagingPath -Recurse -Force
    }
}
)
    $matchedNamespaceStats = @{
        empty = 0
        spreadsheetml = 0
        openxml_standard_other = 0
        microsoft_office_extension = 0
        other = 0
    }

    $stage = "open_candidate_package_readonly"
    $workbookArchive = [System.IO.Compression.ZipFile]::OpenRead($workbook)
    $worksheetEntries = @($workbookArchive.Entries | Where-Object {
        $_.FullName -match '^xl/worksheets/[^/]+\.xml$'
    })
    if ($worksheetEntries.Count -eq 0) {
        Stop-Safe "worksheet_parts_missing"
    }

    foreach ($entry in $worksheetEntries) {
        $worksheetCount++
        $entryStream = $entry.Open()
        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $stage = "create_worksheet_xml_reader"
        $reader = [System.Xml.XmlReader]::Create($entryStream, $settings)
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.Schemas = $schemaSet
        try {
            $stage = "parse_worksheet_xml"
            $document.Load($reader)
        }
        finally {
            $reader.Dispose()
            $entryStream.Dispose()
        }

        $validationEvents = New-Object 'System.Collections.Generic.List[bool]'
        $handler = [System.Xml.Schema.ValidationEventHandler]{
            param($sender, $eventArgs)
            if ($eventArgs.Severity -eq [System.Xml.Schema.XmlSeverityType]::Error) {
                $validationEvents.Add($true)
                $validationStats["error_events"] = [int]$validationStats["error_events"] + 1
                $sourceObject = $eventArgs.Exception.SourceObject
                if ($sourceObject -is [System.Xml.XmlAttribute]) {
                    $validationStats["source_attribute"] = [int]$validationStats["source_attribute"] + 1
                    $sourceKey = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "phone_like")
                    $sourceKeyEmail = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "email")
                    $sourceKeyIdentifier = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "identifier_like")
                    if ($expectedGroups.ContainsKey($sourceKey) -or
                        $expectedGroups.ContainsKey($sourceKeyEmail) -or
                        $expectedGroups.ContainsKey($sourceKeyIdentifier)) {
                        $validationStats["matched_attribute_source"] = [int]$validationStats["matched_attribute_source"] + 1
                    }
                }
                elseif ($sourceObject -is [System.Xml.XmlElement]) {
                    $validationStats["source_element"] = [int]$validationStats["source_element"] + 1
                }
                else {
                    $validationStats["source_other_or_null"] = [int]$validationStats["source_other_or_null"] + 1
                }
            }
            else {
                $validationStats["warning_events"] = [int]$validationStats["warning_events"] + 1
            }
        }
        $stage = "validate_worksheet_against_ecma_schema"
        $document.Validate($handler)
        if ($validationEvents.Count -gt 0) {
            $worksheetSchemaErrors++
        }

        foreach ($element in $document.SelectNodes("//*")) {
            foreach ($attribute in $element.Attributes) {
                if (-not $attribute.Specified) { continue }
                foreach ($rule in @("email", "phone_like", "identifier_like")) {
                    if (-not $detectors[$rule].IsMatch($attribute.Value)) { continue }
                    $key = ("{0}|{1}|{2}" -f $element.LocalName.ToLowerInvariant(),
                        $attribute.LocalName.ToLowerInvariant(), $rule)
                    if (-not $expectedGroups.ContainsKey($key)) { continue }

                    $observed[$key]++
                    $attributeNamespace = [string]$attribute.NamespaceURI
                    $matchedPublishedNamespace = $false
                    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
                        if ($attributeNamespace -ceq [string]$msXlsxAppendixNamespaces[$namespaceCode]) {
                            $msXlsxAppendixNamespaceStats[$namespaceCode] = [int]$msXlsxAppendixNamespaceStats[$namespaceCode] + 1
                            $matchedPublishedNamespace = $true
                            break
                        }
                    }
                    if (-not $matchedPublishedNamespace) {
                        $msXlsxAppendixNamespaceUnmatched++
                    }
                    if ($attributeNamespace -ceq $revisionNamespace) {
                        $revisionUidStats["namespace_total"] = [int]$revisionUidStats["namespace_total"] + 1
                        if ($attribute.LocalName -ceq "uid") {
                            $revisionUidStats["uid_attribute"] = [int]$revisionUidStats["uid_attribute"] + 1
                            if ($element.LocalName -ceq "dataValidation" -and
                                $element.NamespaceURI -ceq $dataValidationNamespace) {
                                $revisionUidStats["uid_on_data_validation"] = [int]$revisionUidStats["uid_on_data_validation"] + 1
                            }
                            else {
                                $revisionUidStats["uid_on_other_context"] = [int]$revisionUidStats["uid_on_other_context"] + 1
                            }
                            if ($stGuidPattern.IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_guid_lexical_valid"] = [int]$revisionUidStats["uid_guid_lexical_valid"] + 1
                            }
                            else {
                                $revisionUidStats["uid_guid_lexical_invalid"] = [int]$revisionUidStats["uid_guid_lexical_invalid"] + 1
                            }
                            if ($detectors["phone_like"].IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_phone_like"] = [int]$revisionUidStats["uid_phone_like"] + 1
                            }
                            if ($detectors["identifier_like"].IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_identifier_like"] = [int]$revisionUidStats["uid_identifier_like"] + 1
                            }
                            if ($detectors["email"].IsMatch([string]$attribute.Value)) {
                                $revisionUidStats["uid_email_like"] = [int]$revisionUidStats["uid_email_like"] + 1
                            }
                        }
                        else {
                            $revisionUidStats["non_uid_attribute"] = [int]$revisionUidStats["non_uid_attribute"] + 1
                        }
                    }
                    if ([string]::IsNullOrEmpty($attributeNamespace)) {
                        $matchedNamespaceStats["empty"] = [int]$matchedNamespaceStats["empty"] + 1
                    }
                    elseif ($attributeNamespace -ceq "http://schemas.openxmlformats.org/spreadsheetml/2006/main") {
                        $matchedNamespaceStats["spreadsheetml"] = [int]$matchedNamespaceStats["spreadsheetml"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.openxmlformats.org/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["openxml_standard_other"] = [int]$matchedNamespaceStats["openxml_standard_other"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.microsoft.com/office/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["microsoft_office_extension"] = [int]$matchedNamespaceStats["microsoft_office_extension"] + 1
                    }
                    else {
                        $matchedNamespaceStats["other"] = [int]$matchedNamespaceStats["other"] + 1
                    }
                    try {
                        $stage = "inspect_matched_attribute_schema_info"
                        $info = $attribute.SchemaInfo
                    }
                    catch {
                        $info = $null
                    }
                    if ($null -eq $info) {
                        $schemaInfoUnavailable++
                    }
                    elseif ($null -eq $info.SchemaAttribute) {
                        $notDeclaredOrWildcard++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Valid) {
                        $declaredValid++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Invalid) {
                        $declaredInvalid++
                    }
                    else {
                        $declaredValidityUnknown++
                    }
                }
            }
        }
    }

    $observedTotal = 0
    foreach ($key in $expectedGroups.Keys) {
        if ($observed[$key] -ne $expectedGroups[$key]) {
            Stop-Safe "candidate_pair_count_reconciliation_failed"
        }
        $observedTotal += $observed[$key]
    }
    if ($observedTotal -ne 21) {
        Stop-Safe "candidate_field_total_reconciliation_failed"
    }

    $stage = "verify_candidate_hash_after"
    $workbookAfter = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($workbookAfter -ne $workbookBefore) {
        Stop-Safe "candidate_hash_changed"
    }

    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=COMPLETE"
    Write-Output "ECMA376_PART4_ARCHIVE_SHA256=VERIFIED"
    Write-Output ("TRANSITIONAL_XSD_FILES_PREFLIGHTED=" + $schemaFiles.Count)
    Write-Output ("TRANSITIONAL_XSD_SCHEMAS_RESOLVED=" + $schemaSet.Count)
    Write-Output ("WORKSHEET_PARTS_READONLY=" + $worksheetCount)
    Write-Output "MATCHED_FIELDS=21"
    Write-Output ("ECMA_SCHEMA_DECLARED_AND_VALID=" + $declaredValid)
    Write-Output ("ECMA_SCHEMA_DECLARED_BUT_VALUE_INVALID=" + $declaredInvalid)
    Write-Output ("ECMA_SCHEMA_DECLARED_VALIDITY_UNKNOWN=" + $declaredValidityUnknown)
    Write-Output ("NO_DECLARATION_OR_WILDCARD=" + $notDeclaredOrWildcard)
    Write-Output ("SCHEMA_INFO_UNAVAILABLE=" + $schemaInfoUnavailable)
    Write-Output ("WORKSHEETS_WITH_SCHEMA_ERRORS=" + $worksheetSchemaErrors)
    Write-Output ("SCHEMA_VALIDATION_ERROR_EVENTS_TOTAL=" + $validationStats["error_events"])
    Write-Output ("SCHEMA_VALIDATION_WARNING_EVENTS_TOTAL=" + $validationStats["warning_events"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ATTRIBUTE=" + $validationStats["source_attribute"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ELEMENT=" + $validationStats["source_element"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_OTHER_OR_NULL=" + $validationStats["source_other_or_null"])
    Write-Output ("SCHEMA_VALIDATION_ERRORS_ON_MATCHED_ATTRIBUTES=" + $validationStats["matched_attribute_source"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_EMPTY=" + $matchedNamespaceStats["empty"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_SPREADSHEETML=" + $matchedNamespaceStats["spreadsheetml"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OPENXML_STANDARD_OTHER=" + $matchedNamespaceStats["openxml_standard_other"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_MICROSOFT_OFFICE_EXTENSION=" + $matchedNamespaceStats["microsoft_office_extension"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OTHER=" + $matchedNamespaceStats["other"])
    $publishedNamespaceTotal = 0
    $publishedNamespaceGroups = 0
    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
        $namespaceCount = [int]$msXlsxAppendixNamespaceStats[$namespaceCode]
        $publishedNamespaceTotal += $namespaceCount
        if ($namespaceCount -gt 0) {
            $publishedNamespaceGroups++
            Write-Output ("MATCHED_" + $namespaceCode + "=" + $namespaceCount)
        }
    }
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_MATCHES=" + $publishedNamespaceTotal)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_GROUPS=" + $publishedNamespaceGroups)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_UNMATCHED=" + $msXlsxAppendixNamespaceUnmatched)
    Write-Output ("MSXLSX15_REVISION_NAMESPACE_MATCHES=" + $revisionUidStats["namespace_total"])
    Write-Output ("MSXLSX15_UID_ATTRIBUTE_MATCHES=" + $revisionUidStats["uid_attribute"])
    Write-Output ("MSXLSX15_NON_UID_ATTRIBUTE_MATCHES=" + $revisionUidStats["non_uid_attribute"])
    Write-Output ("MSXLSX15_UID_ON_CT_DATAVALIDATION=" + $revisionUidStats["uid_on_data_validation"])
    Write-Output ("MSXLSX15_UID_ON_OTHER_CONTEXT=" + $revisionUidStats["uid_on_other_context"])
    Write-Output ("MSXLSX15_UID_ST_GUID_LEXICAL_VALID=" + $revisionUidStats["uid_guid_lexical_valid"])
    Write-Output ("MSXLSX15_UID_ST_GUID_LEXICAL_INVALID=" + $revisionUidStats["uid_guid_lexical_invalid"])
    Write-Output ("MSXLSX15_UID_PHONE_LIKE_DETECTOR_MATCHES=" + $revisionUidStats["uid_phone_like"])
    Write-Output ("MSXLSX15_UID_IDENTIFIER_LIKE_DETECTOR_MATCHES=" + $revisionUidStats["uid_identifier_like"])
    Write-Output ("MSXLSX15_UID_EMAIL_DETECTOR_MATCHES=" + $revisionUidStats["uid_email_like"])
    Write-Output "ALL_FINDINGS_REMAIN_NOT_CLEARED=YES"
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "SOURCE_HASH_UNCHANGED=YES"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
}
catch {
    $caughtException = $_.Exception
    $message = $caughtException.Message
    $rootException = $caughtException
    while ($null -ne $rootException.InnerException) {
        $rootException = $rootException.InnerException
    }
    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=SAFETY_STOP"
    Write-Output ("FAILURE_STAGE=" + $stage)
    Write-Output ("EXCEPTION_CLASS=" + $caughtException.GetType().Name)
    if ($rootException.GetType().Name -ne $caughtException.GetType().Name) {
        Write-Output ("ROOT_CAUSE_CLASS=" + $rootException.GetType().Name)
    }
    if ($null -ne $schemaFailureMessage) {
        Write-Output "SCHEMA_DIAGNOSTIC_SCOPE=PUBLIC_ECMA_XSD_ONLY"
        Write-Output ("SCHEMA_FAILURE_SOURCE_FILE=" + $schemaFailureSource)
        Write-Output ("SCHEMA_FAILURE_LINE=" + $schemaFailureLine)
        Write-Output ("SCHEMA_FAILURE_POSITION=" + $schemaFailurePosition)
        Write-Output ("SCHEMA_FAILURE_MESSAGE=" + $schemaFailureMessage)
    }
    if ($message -like "SAFETY STOP:*") {
        Write-Output ("REASON_CODE=" + $message.Substring("SAFETY STOP: ".Length))
    }
    else {
        Write-Output "REASON_CODE=UNEXPECTED_METHOD_OR_RUNTIME_FAILURE"
    }
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
    exit 2
}
finally {
    if ($null -ne $workbookArchive) { $workbookArchive.Dispose() }
    if ($null -ne $innerArchive) { $innerArchive.Dispose() }
    if ($null -ne $memory) { $memory.Dispose() }
    if ($null -ne $outerArchive) { $outerArchive.Dispose() }
    if ($null -ne $innerEntryStream) { $innerEntryStream.Dispose() }
    if ($downloadCreated -and $null -ne $downloadPath -and (Test-Path -LiteralPath $downloadPath)) {
        Remove-Item -LiteralPath $downloadPath -Force
    }
    if ($stagingCreated -and $null -ne $stagingPath -and (Test-Path -LiteralPath $stagingPath)) {
        Remove-Item -LiteralPath $stagingPath -Recurse -Force
    }
}
)
    $matchedNamespaceStats = @{
        empty = 0
        spreadsheetml = 0
        openxml_standard_other = 0
        microsoft_office_extension = 0
        other = 0
    }

    $stage = "open_candidate_package_readonly"
    $workbookArchive = [System.IO.Compression.ZipFile]::OpenRead($workbook)
    $worksheetEntries = @($workbookArchive.Entries | Where-Object {
        $_.FullName -match '^xl/worksheets/[^/]+\.xml$'
    })
    if ($worksheetEntries.Count -eq 0) {
        Stop-Safe "worksheet_parts_missing"
    }

    foreach ($entry in $worksheetEntries) {
        $worksheetCount++
        $entryStream = $entry.Open()
        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $stage = "create_worksheet_xml_reader"
        $reader = [System.Xml.XmlReader]::Create($entryStream, $settings)
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.Schemas = $schemaSet
        try {
            $stage = "parse_worksheet_xml"
            $document.Load($reader)
        }
        finally {
            $reader.Dispose()
            $entryStream.Dispose()
        }

        $validationEvents = New-Object 'System.Collections.Generic.List[bool]'
        $handler = [System.Xml.Schema.ValidationEventHandler]{
            param($sender, $eventArgs)
            if ($eventArgs.Severity -eq [System.Xml.Schema.XmlSeverityType]::Error) {
                $validationEvents.Add($true)
                $validationStats["error_events"] = [int]$validationStats["error_events"] + 1
                $sourceObject = $eventArgs.Exception.SourceObject
                if ($sourceObject -is [System.Xml.XmlAttribute]) {
                    $validationStats["source_attribute"] = [int]$validationStats["source_attribute"] + 1
                    $sourceKey = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "phone_like")
                    $sourceKeyEmail = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "email")
                    $sourceKeyIdentifier = ("{0}|{1}|{2}" -f $sourceObject.OwnerElement.LocalName.ToLowerInvariant(),
                        $sourceObject.LocalName.ToLowerInvariant(), "identifier_like")
                    if ($expectedGroups.ContainsKey($sourceKey) -or
                        $expectedGroups.ContainsKey($sourceKeyEmail) -or
                        $expectedGroups.ContainsKey($sourceKeyIdentifier)) {
                        $validationStats["matched_attribute_source"] = [int]$validationStats["matched_attribute_source"] + 1
                    }
                }
                elseif ($sourceObject -is [System.Xml.XmlElement]) {
                    $validationStats["source_element"] = [int]$validationStats["source_element"] + 1
                }
                else {
                    $validationStats["source_other_or_null"] = [int]$validationStats["source_other_or_null"] + 1
                }
            }
            else {
                $validationStats["warning_events"] = [int]$validationStats["warning_events"] + 1
            }
        }
        $stage = "validate_worksheet_against_ecma_schema"
        $document.Validate($handler)
        if ($validationEvents.Count -gt 0) {
            $worksheetSchemaErrors++
        }

        foreach ($element in $document.SelectNodes("//*")) {
            foreach ($attribute in $element.Attributes) {
                if (-not $attribute.Specified) { continue }
                foreach ($rule in @("email", "phone_like", "identifier_like")) {
                    if (-not $detectors[$rule].IsMatch($attribute.Value)) { continue }
                    $key = ("{0}|{1}|{2}" -f $element.LocalName.ToLowerInvariant(),
                        $attribute.LocalName.ToLowerInvariant(), $rule)
                    if (-not $expectedGroups.ContainsKey($key)) { continue }

                    $observed[$key]++
                    $attributeNamespace = [string]$attribute.NamespaceURI
                    $matchedPublishedNamespace = $false
                    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
                        if ($attributeNamespace -ceq [string]$msXlsxAppendixNamespaces[$namespaceCode]) {
                            $msXlsxAppendixNamespaceStats[$namespaceCode] = [int]$msXlsxAppendixNamespaceStats[$namespaceCode] + 1
                            $matchedPublishedNamespace = $true
                            break
                        }
                    }
                    if (-not $matchedPublishedNamespace) {
                        $msXlsxAppendixNamespaceUnmatched++
                    }
                    if ([string]::IsNullOrEmpty($attributeNamespace)) {
                        $matchedNamespaceStats["empty"] = [int]$matchedNamespaceStats["empty"] + 1
                    }
                    elseif ($attributeNamespace -ceq "http://schemas.openxmlformats.org/spreadsheetml/2006/main") {
                        $matchedNamespaceStats["spreadsheetml"] = [int]$matchedNamespaceStats["spreadsheetml"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.openxmlformats.org/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["openxml_standard_other"] = [int]$matchedNamespaceStats["openxml_standard_other"] + 1
                    }
                    elseif ($attributeNamespace.StartsWith("http://schemas.microsoft.com/office/", [StringComparison]::Ordinal)) {
                        $matchedNamespaceStats["microsoft_office_extension"] = [int]$matchedNamespaceStats["microsoft_office_extension"] + 1
                    }
                    else {
                        $matchedNamespaceStats["other"] = [int]$matchedNamespaceStats["other"] + 1
                    }
                    try {
                        $stage = "inspect_matched_attribute_schema_info"
                        $info = $attribute.SchemaInfo
                    }
                    catch {
                        $info = $null
                    }
                    if ($null -eq $info) {
                        $schemaInfoUnavailable++
                    }
                    elseif ($null -eq $info.SchemaAttribute) {
                        $notDeclaredOrWildcard++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Valid) {
                        $declaredValid++
                    }
                    elseif ($info.Validity -eq [System.Xml.Schema.XmlSchemaValidity]::Invalid) {
                        $declaredInvalid++
                    }
                    else {
                        $declaredValidityUnknown++
                    }
                }
            }
        }
    }

    $observedTotal = 0
    foreach ($key in $expectedGroups.Keys) {
        if ($observed[$key] -ne $expectedGroups[$key]) {
            Stop-Safe "candidate_pair_count_reconciliation_failed"
        }
        $observedTotal += $observed[$key]
    }
    if ($observedTotal -ne 21) {
        Stop-Safe "candidate_field_total_reconciliation_failed"
    }

    $stage = "verify_candidate_hash_after"
    $workbookAfter = (Get-FileHash -LiteralPath $workbook -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($workbookAfter -ne $workbookBefore) {
        Stop-Safe "candidate_hash_changed"
    }

    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=COMPLETE"
    Write-Output "ECMA376_PART4_ARCHIVE_SHA256=VERIFIED"
    Write-Output ("TRANSITIONAL_XSD_FILES_PREFLIGHTED=" + $schemaFiles.Count)
    Write-Output ("TRANSITIONAL_XSD_SCHEMAS_RESOLVED=" + $schemaSet.Count)
    Write-Output ("WORKSHEET_PARTS_READONLY=" + $worksheetCount)
    Write-Output "MATCHED_FIELDS=21"
    Write-Output ("ECMA_SCHEMA_DECLARED_AND_VALID=" + $declaredValid)
    Write-Output ("ECMA_SCHEMA_DECLARED_BUT_VALUE_INVALID=" + $declaredInvalid)
    Write-Output ("ECMA_SCHEMA_DECLARED_VALIDITY_UNKNOWN=" + $declaredValidityUnknown)
    Write-Output ("NO_DECLARATION_OR_WILDCARD=" + $notDeclaredOrWildcard)
    Write-Output ("SCHEMA_INFO_UNAVAILABLE=" + $schemaInfoUnavailable)
    Write-Output ("WORKSHEETS_WITH_SCHEMA_ERRORS=" + $worksheetSchemaErrors)
    Write-Output ("SCHEMA_VALIDATION_ERROR_EVENTS_TOTAL=" + $validationStats["error_events"])
    Write-Output ("SCHEMA_VALIDATION_WARNING_EVENTS_TOTAL=" + $validationStats["warning_events"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ATTRIBUTE=" + $validationStats["source_attribute"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_ELEMENT=" + $validationStats["source_element"])
    Write-Output ("SCHEMA_VALIDATION_ERROR_SOURCE_OTHER_OR_NULL=" + $validationStats["source_other_or_null"])
    Write-Output ("SCHEMA_VALIDATION_ERRORS_ON_MATCHED_ATTRIBUTES=" + $validationStats["matched_attribute_source"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_EMPTY=" + $matchedNamespaceStats["empty"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_SPREADSHEETML=" + $matchedNamespaceStats["spreadsheetml"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OPENXML_STANDARD_OTHER=" + $matchedNamespaceStats["openxml_standard_other"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_MICROSOFT_OFFICE_EXTENSION=" + $matchedNamespaceStats["microsoft_office_extension"])
    Write-Output ("MATCHED_ATTRIBUTE_NAMESPACE_OTHER=" + $matchedNamespaceStats["other"])
    $publishedNamespaceTotal = 0
    $publishedNamespaceGroups = 0
    foreach ($namespaceCode in $msXlsxAppendixNamespaces.Keys) {
        $namespaceCount = [int]$msXlsxAppendixNamespaceStats[$namespaceCode]
        $publishedNamespaceTotal += $namespaceCount
        if ($namespaceCount -gt 0) {
            $publishedNamespaceGroups++
            Write-Output ("MATCHED_" + $namespaceCode + "=" + $namespaceCount)
        }
    }
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_MATCHES=" + $publishedNamespaceTotal)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_GROUPS=" + $publishedNamespaceGroups)
    Write-Output ("MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_UNMATCHED=" + $msXlsxAppendixNamespaceUnmatched)
    Write-Output "ALL_FINDINGS_REMAIN_NOT_CLEARED=YES"
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "SOURCE_HASH_UNCHANGED=YES"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
}
catch {
    $caughtException = $_.Exception
    $message = $caughtException.Message
    $rootException = $caughtException
    while ($null -ne $rootException.InnerException) {
        $rootException = $rootException.InnerException
    }
    Write-Output "V5_ECMA376_SCHEMA_ATTRIBUTE_AUDIT=SAFETY_STOP"
    Write-Output ("FAILURE_STAGE=" + $stage)
    Write-Output ("EXCEPTION_CLASS=" + $caughtException.GetType().Name)
    if ($rootException.GetType().Name -ne $caughtException.GetType().Name) {
        Write-Output ("ROOT_CAUSE_CLASS=" + $rootException.GetType().Name)
    }
    if ($null -ne $schemaFailureMessage) {
        Write-Output "SCHEMA_DIAGNOSTIC_SCOPE=PUBLIC_ECMA_XSD_ONLY"
        Write-Output ("SCHEMA_FAILURE_SOURCE_FILE=" + $schemaFailureSource)
        Write-Output ("SCHEMA_FAILURE_LINE=" + $schemaFailureLine)
        Write-Output ("SCHEMA_FAILURE_POSITION=" + $schemaFailurePosition)
        Write-Output ("SCHEMA_FAILURE_MESSAGE=" + $schemaFailureMessage)
    }
    if ($message -like "SAFETY STOP:*") {
        Write-Output ("REASON_CODE=" + $message.Substring("SAFETY STOP: ".Length))
    }
    else {
        Write-Output "REASON_CODE=UNEXPECTED_METHOD_OR_RUNTIME_FAILURE"
    }
    Write-Output "PRIVATE_XML_NAMES_PRINTED=NO"
    Write-Output "MATCHED_VALUES_PRINTED=NO"
    Write-Output "WORKBOOK_SAVED=NO"
    Write-Output "MACROS_EXECUTED=NO"
    Write-Output "PRIVACY_ACCEPTANCE=NO"
    Write-Output "OPERATIONAL_ACCEPTANCE=NO"
    exit 2
}
finally {
    if ($null -ne $workbookArchive) { $workbookArchive.Dispose() }
    if ($null -ne $innerArchive) { $innerArchive.Dispose() }
    if ($null -ne $memory) { $memory.Dispose() }
    if ($null -ne $outerArchive) { $outerArchive.Dispose() }
    if ($null -ne $innerEntryStream) { $innerEntryStream.Dispose() }
    if ($downloadCreated -and $null -ne $downloadPath -and (Test-Path -LiteralPath $downloadPath)) {
        Remove-Item -LiteralPath $downloadPath -Force
    }
    if ($stagingCreated -and $null -ne $stagingPath -and (Test-Path -LiteralPath $stagingPath)) {
        Remove-Item -LiteralPath $stagingPath -Recurse -Force
    }
}
