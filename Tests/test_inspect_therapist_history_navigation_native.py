"""COM-free safety tests for the therapist report navigation read-only inventory."""
import inspect

from tools import inspect_therapist_history_navigation_native as diagnostic


def test_navigation_inventory_has_exact_existing_and_new_targets():
    assert diagnostic.SHAPES == {
        "ekaHistory_Back": "ToolbarTherapistDaily",
        "ekaHistory_Master": "GoToMaster",
    }


def test_native_inventory_is_macro_disabled_read_only_no_save():
    source = inspect.getsource(diagnostic.inspect)
    assert source.index("excel.AutomationSecurity = 3") < source.index("excel.Workbooks.Open")
    assert "ReadOnly=True" in source
    assert "workbook.Close(SaveChanges=False)" in source
    assert "target.is_relative_to(ALLOWED)" in source
    assert "digest(target) == original" in source
    assert ".Save(" not in source and ".SaveAs(" not in source


def test_inventory_only_prints_navigation_metadata_not_cells():
    source = inspect.getsource(diagnostic.inspect)
    assert ".Cells(" not in source and ".UsedRange" not in source
    assert "SHAPES.items()" in source


def test_native_inventory_can_require_the_new_master_button_after_install():
    source = inspect.getsource(diagnostic.inspect)
    assert "require_master: bool = False" in source
    assert 'if name == "ekaHistory_Back" or require_master:' in source
    main = inspect.getsource(diagnostic.main)
    assert '"--require-master"' in main
