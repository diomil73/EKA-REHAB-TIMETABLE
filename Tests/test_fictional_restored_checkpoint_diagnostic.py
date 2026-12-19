"""Read-only restore witness XML diagnostics must not leak XML cell/control values."""
from tools.diagnose_fictional_restored_checkpoint_native import xml_deltas


def test_xml_delta_reports_only_attribute_names_and_paths():
    a = b'<root><control id="old-name" text="FICTIONAL-SECRET"/></root>'
    b = b'<root><control id="new-name" text="OTHER-FICTIONAL-SECRET"/></root>'
    count, details = xml_deltas(a, b)
    assert count == 1
    assert details == ("/root/control[1] ATTRIBUTES_CHANGED=id,text",)
    assert "SECRET" not in repr(details)


def test_xml_delta_semantically_equal_attribute_order_and_namespace_prefix():
    a = b'<r xmlns:a="urn:one"><a:c x="1" y="2"/></r>'
    b = b'<r xmlns:b="urn:one"><b:c y="2" x="1"/></r>'
    assert xml_deltas(a, b) == (0, ())


def test_xml_delta_bounded_and_reports_text_without_value():
    a = b'<root><c>FICTIONAL-OLD</c><c a="1"/></root>'
    b = b'<root><c>FICTIONAL-NEW</c><c a="2"/><c/></root>'
    count, details = xml_deltas(a, b, max_details=1)
    assert count == 3 and len(details) == 1
    assert "FICTIONAL" not in repr(details)
