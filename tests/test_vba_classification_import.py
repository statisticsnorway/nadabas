from pathlib import Path

VBA = Path(__file__).resolve().parents[1] / "vba"


def test_main_database_import_refreshes_an_already_loaded_classification_list():
    source = (VBA / "modules" / "SaveClassifications.bas").read_text(encoding="ascii")
    procedure = source.split("Public Function LoadClassificationsFromExport", 1)[
        1
    ].split("End Function", 1)[0]
    refresh = (
        "If Not Target.DbIsExch Then Target.ClassificationsIsLoaded = False\n"
        "    Target.LoadClassifications"
    )
    assert procedure.index("SaveToDB") < procedure.index(refresh)

    form = (VBA / "forms" / "frmClassification.frm").read_text(encoding="ascii")
    assert (
        "If LoadClassificationsFromExport(ImportDatabase) Then Initialize True" in form
    )


def test_main_database_import_reloads_the_list_before_checking_an_existing_name():
    source = (VBA / "modules" / "SaveClassifications.bas").read_text(encoding="ascii")
    assert (
        "If Not Target.DbIsExch Then Target.LoadClassifications\n"
        "        Set classi = Target.GetClassification(CStr(sname))" in source
    )


def test_import_routes_bind_the_database_and_reject_a_changed_target_before_saving():
    commands = (VBA / "modules" / "cmdClassifications.bas").read_text(encoding="ascii")
    source = (VBA / "modules" / "SaveClassifications.bas").read_text(encoding="ascii")

    assert "ViewOrManageClassifications True, BaseDb" in commands
    assert "ViewOrManageClassifications True, ExchDB" in commands
    assert "frmClassification.SetImportDatabase Database" in commands
    assert 'If Target.DbIsExch Then DatabaseLabel = "Exchange"' in source
    assert "Target.DbDisplayName" in source

    write = source.split("If savesheet Then", 1)[1]
    assert write.index("If Not (CurrentDB Is Target) Then GoTo DatabaseChanged") < (
        write.index("SaveToDB")
    )
