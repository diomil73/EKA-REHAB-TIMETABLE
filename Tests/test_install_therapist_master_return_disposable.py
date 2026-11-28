"""COM-free surgical installer safety and scope contracts."""
import inspect

from tools import install_therapist_master_return_disposable as installer


def test_surgical_installer_restricts_to_new_preview_copy():
    src = inspect.getsource(installer.install)
    assert "not _is_disposable(source)" in src
    assert "not _is_disposable(output)" in src
    assert "output.exists()" in src
    assert "shutil.copy2(source, output)" in src
    assert "digest(output) != source_sha" in src
    assert "digest(source) == source_sha" in src


def test_surgical_installer_never_uses_mutating_vba_or_clear_contents():
    src = inspect.getsource(installer.install)
    assert "excel.AutomationSecurity = 3" in src
    assert src.index("excel.AutomationSecurity = 3") < src.index("excel.Workbooks.Open")
    assert 'ws.Shapes.AddShape(5, left, top, width, 24.0)' in src
    assert 'shape.Name = NEW' in src
    assert 'shape.OnAction = "GoToMaster"' in src
    assert 'module = workbook.VBProject.VBComponents("modMasterToolbar").CodeModule' in src
    assert 'workbook.Save()' in src
    for forbidden in (".Cells.Clear", ".ClearContents", ".CodeModule.AddFromString",
                      "VBComponents.Remove", "VBComponents.Add", "SaveAs("):
        assert forbidden not in src


def test_navigation_leaves_first_row_and_back_button_unchanged():
    src = inspect.getsource(installer.install)
    assert "if not bool(back.Visible) or _action(back) != \"ToolbarTherapistDaily\"" in src
    assert "top = float(back.Top) + float(back.Height) + 6.0" in src
    assert 'shape.TextFrame2.TextRange.Text = "← MASTER"' in src
    assert "if bool(ws.ProtectDrawingObjects)" in src
    assert "NATIVE_READBACK_REQUIRED=YES" in src
