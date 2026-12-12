"""Static safety-contract tests for the Windows-only ECMA-376 private XSD audit."""
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "Python" / "tools" / "audit_private_v5_unknown_xml_pairs_ecma_schema_readonly.ps1"


def test_uses_hash_pinned_official_ecma_transitional_schema_source():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip" in source
    assert "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd" in source
    assert "OfficeOpenXML-XMLSchema-Transitional.zip" in source
    assert "sml.xsd" in source
    assert "dml-spreadsheetDrawing.xsd" in source
    assert "shared-commonSimpleTypes.xsd" in source
    assert "shared-relationshipReference.xsd" in source


def test_reconciles_four_private_groups_and_keeps_all_findings_not_cleared():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "DIOMIL_V5_UNRESOLVED_XML_PAIR_REVIEW_PRIVATE.csv" in source
    assert "DIOMIL_V5_XML_PAIR_REVIEW_DECISIONS_PRIVATE.csv" in source
    assert "$reportRows.Count -ne 4 -or $decisionRows.Count -ne 4" in source
    assert '$expectedTotal -ne 21' in source
    assert 'UNKNOWN_REQUIRES_REVIEW' in source
    assert 'NOT_CLEARED' in source
    assert "candidate_pair_count_reconciliation_failed" in source


def test_schema_validation_is_read_only_and_outputs_no_private_names_or_values():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "[System.IO.Compression.ZipFile]::OpenRead($workbook)" in source
    assert "$document.Validate($handler)" in source
    assert "$attribute.SchemaInfo" in source
    assert "$info.SchemaAttribute" in source
    assert "PRIVATE_XML_NAMES_PRINTED=NO" in source
    assert "MATCHED_VALUES_PRINTED=NO" in source
    assert "WORKBOOK_SAVED=NO" in source
    assert "MACROS_EXECUTED=NO" in source
    assert "PRIVACY_ACCEPTANCE=NO" in source
    assert "OPERATIONAL_ACCEPTANCE=NO" in source
    assert ".Save(" not in source
    assert "Workbooks.Open" not in source
    assert "Application.Run" not in source


def test_schema_dependencies_are_local_and_temporary_cleanup_is_owned():
    source = SCRIPT.read_text(encoding="utf-8")
    assert "external_or_escaping_schema_dependency" in source
    assert "schema_dependency_missing_or_escaping" in source
    assert "$downloadCreated = $false" in source
    assert "$stagingCreated = $false" in source
    assert "if ($downloadCreated -and" in source
    assert "if ($stagingCreated -and" in source
    assert "XmlResolver = $null" in source
    assert "DtdProcessing]::Prohibit" in source

def test_powershell_parser_accepts_script_when_host_is_available(tmp_path):
    import os
    import shutil
    import subprocess

    executable = shutil.which("pwsh") or shutil.which("powershell")
    if executable is None:
        import pytest
        pytest.skip("PowerShell parser is unavailable on this runner")
    env = os.environ.copy()
    env["DIOMIL_PS_SCRIPT"] = str(SCRIPT)
    command = (
        "$tokens=$null; $errors=$null; "
        "[System.Management.Automation.Language.Parser]::ParseFile("
        "$env:DIOMIL_PS_SCRIPT,[ref]$tokens,[ref]$errors) | Out-Null; "
        "if ($errors.Count -gt 0) { "
        '$errors | ForEach-Object { Write-Output (("{0}:{1}:{2}" -f $_.Extent.StartLineNumber, $_.Extent.StartColumnNumber, $_.ErrorId)) }; exit 1 }'
    )
    result = subprocess.run(
        [executable, "-NoProfile", "-Command", command],
        capture_output=True, text=True, env=env, check=False,
    )
    assert result.returncode == 0, result.stdout + result.stderr


def test_reports_safe_failure_stage_and_root_exception_class():
    source = SCRIPT.read_text(encoding="utf-8")
    assert '$stage = "initial_preflight"' in source
    assert 'Write-Output ("FAILURE_STAGE=" + $stage)' in source
    assert 'Write-Output ("EXCEPTION_CLASS=" + $caughtException.GetType().Name)' in source
    assert 'Write-Output ("ROOT_CAUSE_CLASS=" + $rootException.GetType().Name)' in source
    assert 'UNEXPECTED_METHOD_OR_RUNTIME_FAILURE' in source
    assert 'MATCHED_VALUES_PRINTED=NO' in source
    assert 'PRIVACY_ACCEPTANCE=NO' in source


def test_schema_set_adds_only_root_and_resolves_preflighted_dependencies_once():
    source = SCRIPT.read_text(encoding="utf-8")
    assert '$schemaSet.XmlResolver = New-Object System.Xml.XmlUrlResolver' in source
    assert '$schemaSet.Add($spreadsheetNamespace, $rootSchema[0].FullName)' in source
    assert 'foreach ($schemaFile in $schemaFiles)' not in source[source.index('$schemaSet = New-Object'):source.index('$stage = "compile_transitional_schema_set"')]
    assert 'transitional_schema_dependency_closure_incomplete' in source
    assert 'TRANSITIONAL_XSD_SCHEMAS_RESOLVED=' in source


def test_root_schema_failure_emits_only_public_xsd_diagnostics():
    source = SCRIPT.read_text(encoding="utf-8")
    assert 'SCHEMA_DIAGNOSTIC_SCOPE=PUBLIC_ECMA_XSD_ONLY' in source
    assert 'SCHEMA_FAILURE_SOURCE_FILE=' in source
    assert 'SCHEMA_FAILURE_LINE=' in source
    assert 'SCHEMA_FAILURE_POSITION=' in source
    assert 'SCHEMA_FAILURE_MESSAGE=' in source
    assert '$schemaSet.Add($spreadsheetNamespace, $rootSchema[0].FullName)' in source
    assert 'WORKBOOK_SAVED=NO' in source
    assert 'MATCHED_VALUES_PRINTED=NO' in source


def test_spreadsheet_root_schema_uses_and_verifies_its_explicit_target_namespace():
    source = SCRIPT.read_text(encoding="utf-8")
    namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    assert f'$spreadsheetNamespace = "{namespace}"' in source
    assert '$declaredRootNamespace = [string]$rootSchemaDocument.DocumentElement.GetAttribute("targetNamespace")' in source
    assert '$declaredRootNamespace -cne $spreadsheetNamespace' in source
    assert '$schemaSet.Add($spreadsheetNamespace, $rootSchema[0].FullName)' in source
    assert '$schemaSet.Add($null, $rootSchema[0].FullName)' not in source


def test_validation_diagnostics_are_aggregate_only_and_distinguish_matched_attribute_errors():
    source = SCRIPT.read_text(encoding="utf-8")
    assert '$eventArgs.Exception.SourceObject' in source
    assert 'matched_attribute_source' in source
    assert 'SCHEMA_VALIDATION_ERRORS_ON_MATCHED_ATTRIBUTES=' in source
    assert 'SCHEMA_VALIDATION_ERROR_SOURCE_ATTRIBUTE=' in source
    assert 'SCHEMA_VALIDATION_ERROR_SOURCE_ELEMENT=' in source
    assert 'SCHEMA_VALIDATION_ERROR_SOURCE_OTHER_OR_NULL=' in source
    assert 'MATCHED_ATTRIBUTE_NAMESPACE_EMPTY=' in source
    assert 'MATCHED_ATTRIBUTE_NAMESPACE_SPREADSHEETML=' in source
    assert 'MATCHED_ATTRIBUTE_NAMESPACE_OPENXML_STANDARD_OTHER=' in source
    assert 'MATCHED_ATTRIBUTE_NAMESPACE_MICROSOFT_OFFICE_EXTENSION=' in source
    assert 'MATCHED_ATTRIBUTE_NAMESPACE_OTHER=' in source
    assert '$eventArgs.Message' not in source
    assert 'MATCHED_VALUES_PRINTED=NO' in source
    assert 'PRIVATE_XML_NAMES_PRINTED=NO' in source


def test_matches_private_attribute_namespaces_to_public_ms_xlsx_appendix_without_printing_uris():
    source = SCRIPT.read_text(encoding="utf-8")
    assert '$msXlsxAppendixNamespaces = [ordered]@{' in source
    assert 'MSXLSX_01' in source and 'MSXLSX_45' in source
    assert 'MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_MATCHES=' in source
    assert 'MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_GROUPS=' in source
    assert 'MS_XLSX_APPENDIX_SCHEMA_NAMESPACE_UNMATCHED=' in source
    assert 'Write-Output ($attributeNamespace' not in source
    assert 'MATCHED_VALUES_PRINTED=NO' in source
    assert 'PRIVATE_XML_NAMES_PRINTED=NO' in source


def test_ms_xlsx_revision_uid_semantics_are_aggregate_only():
    source = SCRIPT.read_text(encoding="utf-8")
    assert '$revisionUidStats = @{' in source
    assert '$element.LocalName -ceq "dataValidation"' in source
    assert '$attribute.LocalName -ceq "uid"' in source
    assert '$stGuidPattern.IsMatch([string]$attribute.Value)' in source
    assert 'MSXLSX15_UID_ON_CT_DATAVALIDATION=' in source
    assert 'MSXLSX15_UID_ST_GUID_LEXICAL_VALID=' in source
    assert 'MSXLSX15_UID_ST_GUID_LEXICAL_INVALID=' in source
    assert 'MSXLSX15_UID_PHONE_LIKE_DETECTOR_MATCHES=' in source
    assert 'Write-Output ($attribute.LocalName' not in source
    assert 'Write-Output ($attribute.Value' not in source
    assert 'MATCHED_VALUES_PRINTED=NO' in source
    assert 'PRIVATE_XML_NAMES_PRINTED=NO' in source
