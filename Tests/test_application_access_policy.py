import pytest

from rehab_core.application_access_policy import (
    AccessRole,
    ReadResource,
    WriteScope,
    can_edit_scope,
    can_print_master,
    can_print_resource,
    can_view_resource,
    read_resources_for,
    write_scopes_for,
)


def test_all_roles_can_view_and_print_common_master():
    for role in AccessRole:
        assert can_view_resource(role, ReadResource.MASTER)
        assert can_print_master(role)
        assert can_print_resource(role, ReadResource.MASTER)


def test_only_superuser_sees_all_declared_read_resources():
    for role in AccessRole:
        for resource in ReadResource:
            assert can_view_resource(role, resource) is (
                role is AccessRole.SUPERUSER
                or resource is ReadResource.MASTER
                or (
                    role is AccessRole.PHYSIOTHERAPIST
                    and resource in {
                        ReadResource.THERAPY_REPLACEMENT,
                        ReadResource.DAILY_THERAPIST,
                    }
                )
                or (
                    role is AccessRole.ADMINISTRATOR_OBSERVER
                    and resource is ReadResource.PATIENT_PROGRESS
                )
            )


def test_physiotherapist_has_only_confirmed_additional_read_resources():
    assert read_resources_for(AccessRole.PHYSIOTHERAPIST) == frozenset(
        {
            ReadResource.MASTER,
            ReadResource.THERAPY_REPLACEMENT,
            ReadResource.DAILY_THERAPIST,
        }
    )


def test_administrator_observer_has_patient_progress_but_no_statistics():
    assert can_view_resource(
        AccessRole.ADMINISTRATOR_OBSERVER, ReadResource.PATIENT_PROGRESS
    )
    assert not can_view_resource(
        AccessRole.ADMINISTRATOR_OBSERVER, ReadResource.PATIENT_STATISTICS
    )
    assert not can_view_resource(
        AccessRole.ADMINISTRATOR_OBSERVER, ReadResource.THERAPIST_STATISTICS
    )


@pytest.mark.parametrize(
    ("role", "expected"),
    [
        (
            AccessRole.PHYSIOTHERAPIST,
            {
                WriteScope.PHYSIOTHERAPY,
                WriteScope.RECLINING,
                WriteScope.POOL,
                WriteScope.ROBOTICS,
                WriteScope.AFTERNOON_PROGRAM,
            },
        ),
        (AccessRole.OCCUPATIONAL_THERAPIST, {WriteScope.OCCUPATIONAL_THERAPY}),
        (AccessRole.SPEECH_THERAPIST, {WriteScope.SPEECH_THERAPY}),
        (AccessRole.PSYCHOLOGIST, {WriteScope.PSYCHOLOGY}),
        (AccessRole.SPECIAL_PE_INSTRUCTOR, {WriteScope.SPECIAL_PE}),
        (AccessRole.OBSERVER, set()),
        (AccessRole.ADMINISTRATOR_OBSERVER, set()),
    ],
)
def test_non_superuser_write_scopes_are_exact(role, expected):
    assert write_scopes_for(role) == frozenset(expected)
    for scope in WriteScope:
        assert can_edit_scope(role, scope) is (scope in expected)


def test_superuser_can_edit_every_declared_and_future_write_scope():
    assert write_scopes_for(AccessRole.SUPERUSER) == frozenset(WriteScope)
    assert all(can_edit_scope(AccessRole.SUPERUSER, scope) for scope in WriteScope)
    assert can_edit_scope(AccessRole.SUPERUSER, "future_admin_scope")


def test_superuser_can_view_unlisted_workbook_sheets():
    assert can_view_resource(AccessRole.SUPERUSER, "future_workbook_sheet")


def test_observer_and_administrator_observer_cannot_edit_any_scope():
    for role in (AccessRole.OBSERVER, AccessRole.ADMINISTRATOR_OBSERVER):
        assert not any(can_edit_scope(role, scope) for scope in WriteScope)


def test_printing_does_not_expand_to_other_sheets():
    for role in AccessRole:
        for resource in ReadResource:
            assert can_print_resource(role, resource) is (
                resource is ReadResource.MASTER
            )


def test_unspecified_professional_visibility_fails_closed_to_master():
    for role in (
        AccessRole.OCCUPATIONAL_THERAPIST,
        AccessRole.SPEECH_THERAPIST,
        AccessRole.PSYCHOLOGIST,
        AccessRole.SPECIAL_PE_INSTRUCTOR,
    ):
        assert read_resources_for(role) == frozenset({ReadResource.MASTER})


def test_invalid_role_or_resource_fails_closed():
    assert not can_view_resource("superuser", ReadResource.MASTER)
    assert not can_view_resource(AccessRole.OBSERVER, "MASTER")
    assert not can_view_resource(AccessRole.SUPERUSER, " ")
    assert not can_edit_scope("observer", WriteScope.PHYSIOTHERAPY)
    assert not can_edit_scope(AccessRole.OBSERVER, "physiotherapy")
    assert not can_print_master("observer")
    assert read_resources_for("observer") == frozenset()
    assert write_scopes_for("observer") == frozenset()


def test_declared_policy_collections_are_immutable():
    with pytest.raises(AttributeError):
        read_resources_for(AccessRole.SUPERUSER).add(ReadResource.MASTER)
    with pytest.raises(AttributeError):
        write_scopes_for(AccessRole.PHYSIOTHERAPIST).add(WriteScope.PHYSIOTHERAPY)
