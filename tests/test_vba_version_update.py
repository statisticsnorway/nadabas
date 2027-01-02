import csv
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

REPOSITORY_ROOT = Path(__file__).resolve().parents[1]


class VbaVersionUpdateTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.update_source = (
            REPOSITORY_ROOT / "vba" / "modules" / "InterfaceVersionUpdate.bas"
        ).read_text(encoding="utf-8-sig")
        cls.startup_source = (
            REPOSITORY_ROOT / "vba" / "modules" / "AutoOpenClose.bas"
        ).read_text(encoding="utf-8-sig")
        cls.open_database_source = (
            REPOSITORY_ROOT / "vba" / "modules" / "cmdOpen_Close_Database.bas"
        ).read_text(encoding="utf-8-sig")
        cls.ribbon_source = (
            REPOSITORY_ROOT / "vba" / "modules" / "RibbonUI.bas"
        ).read_text(encoding="utf-8-sig")
        cls.about_source = (
            REPOSITORY_ROOT / "vba" / "forms" / "dlgAbout.frm"
        ).read_text(encoding="utf-8-sig")
        cls.language_dialog_source = (
            REPOSITORY_ROOT / "vba" / "forms" / "dlgSelectLanguage.frm"
        ).read_text(encoding="utf-8-sig")
        cls.settings_source = (
            REPOSITORY_ROOT / "vba" / "classes" / "clsUserSettings.cls"
        ).read_text(encoding="utf-8-sig")
        cls.tables_source = (
            REPOSITORY_ROOT / "vba" / "modules" / "DbCreateTables.bas"
        ).read_text(encoding="utf-8-sig")

    def test_release_source_is_version_6_02_018_without_test_override(self):
        self.assertIn(
            'Private Const CURRENT_VERSION As String = "6.02.019"',
            self.update_source,
        )
        self.assertIn(
            "Public Function InstalledVersion() As String", self.update_source
        )
        self.assertIn("InstalledVersion = CURRENT_VERSION", self.update_source)
        self.assertIn(
            "Me.VersionNumber.Caption = InterfaceVersionUpdate.InstalledVersion",
            self.about_source,
        )
        self.assertNotIn("TEST_LATEST_VERSION", self.update_source)

    def test_check_is_scheduled_after_startup_preference_is_loaded(self):
        settings_position = self.startup_source.index(
            "InterfaceVersionUpdate.LoadStartupVersionCheckPreference"
        )
        schedule_position = self.startup_source.index(
            "InterfaceVersionUpdate.ScheduleLatestVersionCheck"
        )

        self.assertGreater(schedule_position, settings_position)
        self.assertIn(
            "InterfaceVersionUpdate.CancelScheduledVersionCheck", self.startup_source
        )

    def test_managed_session_hands_off_checks_without_changing_saved_preferences(self):
        bridge = self.update_source.split("' BEGIN MANAGED UPDATE BRIDGE")[1].split(
            "' END MANAGED UPDATE BRIDGE"
        )[0]
        self.assertIn("managedUpdates = True", bridge)
        self.assertIn("CancelScheduledVersionCheck", bridge)
        self.assertIn('Application.Run "NADABAS.CheckUpdates"', bridge)
        self.assertNotIn("SaveSetting", bridge)
        for name in (
            "ScheduleLatestVersionCheck",
            "CheckLatestVersion",
            "CheckLatestVersionManually",
        ):
            procedure = self.update_source.split("Public Sub " + name + "(")[1].split(
                "End Sub"
            )[0]
            if name == "CheckLatestVersionManually":
                self.assertIn("If managedUpdates Then", procedure)
                self.assertIn("ShowManagedUpdateStatus", procedure)
            else:
                self.assertIn(
                    "If managedUpdates Or NativeUpdate.IsInstalledAddIn Then", procedure
                )

    def test_direct_addin_hands_off_only_an_explicit_click(self):
        manual = self.update_source.split("Public Sub CheckLatestVersionManually()")[
            1
        ].split("End Sub")[0]
        handoff = manual.split("If NativeUpdate.IsInstalledAddIn Then")[1].split(
            "End If"
        )[0]
        self.assertIn("NativeUpdate.CheckForUpdates", handoff)
        self.assertIn("Exit Sub", handoff)
        self.assertLess(manual.index(handoff), manual.index("SaveSetting"))
        self.assertEqual(self.update_source.count("NativeUpdate.CheckForUpdates"), 1)
        native = (REPOSITORY_ROOT / "vba/modules/NativeUpdate.bas").read_text(
            encoding="utf-8-sig"
        )
        self.assertEqual(
            native.splitlines()[:2], ["Option Explicit", "Option Private Module"]
        )
        self.assertIn('root & "\\AddIn\\NADABAS.xlam"', native)
        self.assertIn('folder & "\\Nadabas.NativeUpdate.exe"', native)
        self.assertIn("If ApprovedHelper(helper, handle) Then", native)
        self.assertIn('StrPtr("check")', native)
        self.assertNotIn("SaveSetting", native)
        self.assertNotIn("WinHttp", native)
        publisher = (
            REPOSITORY_ROOT / "dotnet/src/Nadabas.PackageUpdate/PublisherTrust.cs"
        ).read_text()
        pin = publisher.split('string Thumbprint = "')[1].split('"')[0]
        self.assertIn(f'PUBLISHER As String = "{pin}"', native)

    def test_legacy_tag_accepts_dotted_prefix_before_bare_v(self):
        normalize = self.update_source.split("Private Function NormalizeVersion")[1]
        dotted = normalize.index('If LCase$(Left$(versionText, 2)) = "v." Then')
        bare = normalize.index('ElseIf LCase$(Left$(versionText, 1)) = "v" Then')
        self.assertIn("Mid$(versionText, 3)", normalize[dotted:bare])
        self.assertIn("Mid$(versionText, 2)", normalize[bare:])
        self.assertIn('InStr(1, versionText, "..", vbBinaryCompare)', normalize)
        self.assertNotIn("Check the network connection", self.update_source)

    def test_database_setting_is_applied_after_loading(self):
        settings_position = self.open_database_source.index(
            "Usersettings.LoadUserSettings"
        )
        apply_position = self.open_database_source.index(
            "InterfaceVersionUpdate.ApplyDatabaseVersionCheckSetting"
        )

        self.assertGreater(apply_position, settings_position)

    def test_scheduled_check_uses_excel_idle_window_and_weekly_cache(self):
        self.assertIn("Application.OnTime", self.update_source)
        self.assertIn("STARTUP_DELAY_SECONDS As Long = 5", self.update_source)
        self.assertIn("Public Sub RunScheduledVersionCheck()", self.update_source)
        self.assertIn("CHECK_INTERVAL_DAYS As Long = 7", self.update_source)
        self.assertIn(
            "CLng(Date) - lastCheckDay >= CHECK_INTERVAL_DAYS", self.update_source
        )

    def test_check_uses_latest_published_github_release(self):
        self.assertIn(
            '"https://api.github.com/repos/statisticsnorway/nadabas/releases/latest"',
            self.update_source,
        )
        self.assertIn('request.Open "GET", RELEASE_API_URL, False', self.update_source)
        self.assertIn('ExtractJsonString(responseText, "tag_name")', self.update_source)
        self.assertIn('request.SetRequestHeader "User-Agent"', self.update_source)

    def test_check_is_bounded_and_failure_tolerant(self):
        self.assertIn("request.SetTimeouts 3000, 3000, 5000, 5000", self.update_source)
        self.assertIn(
            'REGISTRY_LAST_CHECK As String = "LastCheckDay"', self.update_source
        )
        self.assertIn(
            'REGISTRY_LATEST_VERSION As String = "LatestVersion"', self.update_source
        )
        self.assertIn("On Error GoTo CheckFailed", self.update_source)
        self.assertIn("CheckFailed:", self.update_source)

    def test_notification_is_localized_but_never_downloads_or_installs(self):
        self.assertIn("Private Sub ShowUpdateAvailable", self.update_source)
        self.assertIn("MsgBox(messageText, vbYesNo + vbInformation", self.update_source)
        self.assertIn("ThisWorkbook.FollowHyperlink", self.update_source)
        self.assertIn("Case 6", self.update_source)
        self.assertIn("Versi terpasang:", self.update_source)
        self.assertIn("Address:=DOWNLOAD_URL", self.update_source)
        self.assertNotIn("DOWNLOAD_PAGE_URL", self.update_source)
        self.assertIn(
            '"https://nadabas.net/nadabas/documents-and-downloads"',
            self.update_source,
        )
        self.assertNotIn("URLDownloadToFile", self.update_source)
        self.assertNotIn("ADODB.Stream", self.update_source)
        self.assertNotIn('request.Open "POST"', self.update_source)

    def test_indonesian_language_uses_resource_column_6(self):
        self.assertIn("Private Sub OptionButton4_Click()", self.language_dialog_source)
        self.assertIn("lancode = 6", self.language_dialog_source)

    def test_about_dialog_shows_version_but_is_not_an_update_control(self):
        self.assertIn("Translateform Me", self.about_source)
        self.assertIn("InterfaceVersionUpdate.InstalledVersion", self.about_source)
        self.assertNotIn("CheckLatestVersionClick", self.about_source)
        self.assertNotIn("WithEvents releaseButton", self.about_source)

    def test_about_shows_the_fixed_date_of_the_published_release(self):
        about_date = self.update_source.split(
            "Public Function AboutBuildDate() As String", 1
        )[1].split("End Function", 1)[0]
        self.assertIn(
            'Private Const RELEASE_DATE_ISO As String = "2027-01-01"',
            self.update_source,
        )
        self.assertEqual(about_date.strip(), "AboutBuildDate = RELEASE_DATE_ISO")
        self.assertIn(
            "Me.Label2.Caption = InterfaceVersionUpdate.AboutBuildDate",
            self.about_source,
        )

    def test_only_administrator_can_change_database_wide_setting(self):
        self.assertIn("Public CheckForUpdates As Boolean", self.settings_source)
        self.assertIn("CheckForUpdates = True", self.settings_source)
        self.assertIn('GetColumn("CheckForUpdates")', self.settings_source)
        self.assertIn('PutColumn "CheckForUpdates"', self.settings_source)
        self.assertIn('AddLongCol "CheckForUpdates"', self.tables_source)
        self.assertIn(
            "If NadabasIsSleeping Or Not isAdministrator Then Exit Sub",
            self.ribbon_source,
        )
        self.assertIn("Usersettings.SaveSettingsToDB", self.ribbon_source)

    def test_both_ribbon_variants_put_update_controls_under_administration(self):
        for name in ("customUI.xml", "customUI14.xml"):
            tree = ET.parse(REPOSITORY_ROOT / "vba" / "customUI" / name)
            parent = {child: element for element in tree.iter() for child in element}
            controls = {
                element.attrib.get("id"): element
                for element in tree.iter()
                if element.attrib.get("id")
            }

            check_button = controls["btnCheckNadabasVersion"]
            toggle = controls["tglVersionCheck"]
            self.assertEqual(parent[check_button].attrib["id"], "mnuAdministration")
            self.assertEqual(parent[toggle].attrib["id"], "mnuAdministration")
            self.assertEqual(
                check_button.attrib["onAction"],
                "NADABAS.InterfaceVersionUpdate.CheckLatestVersionClick",
            )
            self.assertEqual(
                toggle.attrib["onAction"], "NADABAS.RibbonUI.VersionCheckClick"
            )
            self.assertEqual(
                controls["btnAbout"].attrib["getLabel"],
                "NADABAS.RibbonUI.CommonGetLabel",
            )

    def test_language_resource_rows_are_complete_for_release(self):
        path = REPOSITORY_ROOT / "vba" / "resources" / "office-ui.csv"
        with path.open(encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))

        self.assertEqual(
            {(row["sheet"], row["key"], row["control"]) for row in rows},
            {
                ("Ribbon", "btnCheckNadabasVersion", ""),
                ("Ribbon", "tglShowExchangeTools", ""),
                ("Ribbon", "tipExchangeTools", ""),
                ("Ribbon", "helpExchangeTools", ""),
                ("Messages", "ExchangePreferenceError", ""),
                ("Messages", "ManagedUpdateUnavailable", ""),
                ("Messages", "NativeUpdateUnavailable", ""),
                ("Messages", "DimensionLengthInvalid", ""),
                ("Ribbon", "tglVersionCheck", ""),
                ("Ribbon", "tglShowExchangeTools", ""),
                ("Ribbon", "tipExchangeTools", ""),
                ("Ribbon", "helpExchangeTools", ""),
                ("Forms", "dlgPutLog", "cmdYesAll"),
                ("Forms", "dlgPutLog", "cmdNoAll"),
                ("Forms", "frmKeyFamily", "cmdEditStructure"),
                ("Forms", "frmKeyFamily", "cmdAddDimension"),
                ("Forms", "frmKeyFamily", "cmdRemoveDimension"),
                ("Forms", "frmKeyFamily", "cmdRenameDimension"),
                ("Forms", "frmKeyFamily", "cmdChangeDimensionLength"),
                ("Forms", "frmKeyFamily", "cmdApplySchemaChanges"),
                ("Forms", "frmKeyFamily", "cmdPrepareWorkbookMigration"),
                ("Forms", "frmKeyFamily", "cmdApplyWorkbookMigration"),
                ("Forms", "frmKeyFamily", "lblKeyFamilySection"),
                ("Forms", "frmKeyFamily", "lblDimensionsSection"),
                ("Forms", "frmKeyFamily", "lblWorkbooksSection"),
                ("Forms", "frmKeyFamily", "lblMaintenanceSection"),
                ("Messages", "M117", ""),
                ("Messages", "M117B", ""),
                ("Messages", "M215A", ""),
                ("Messages", "M215B", ""),
                ("Messages", "M215C", ""),
                ("Messages", "M216", ""),
                ("Messages", "ManagedUpdateUnavailable", ""),
                ("Messages", "DimensionLengthInvalid", ""),
                ("Messages", "ExchangePreferenceError", ""),
                ("Messages", "FilePassFor", ""),
                ("Messages", "FilePassSatellite", ""),
                ("Messages", "FilePassCopies", ""),
                ("Messages", "FilePassGroup", ""),
                ("Messages", "FilePassRemove", ""),
                ("Messages", "FilePassConvert", ""),
                ("Messages", "FilePassLength", ""),
                ("Messages", "FilePassMismatch", ""),
                ("Messages", "FilePassStopped", ""),
                ("Messages", "FilePassBatch", ""),
                ("Ribbon", "btnConvertToxlsb", ""),
                ("Messages", "ConvertIncomplete", ""),
                ("Messages", "ConvertCloseFile", ""),
                ("Messages", "MasterPasswordLabel", ""),
                ("Messages", "MasterOpenKey", ""),
                ("Messages", "MasterWriteKey", ""),
                ("Messages", "MasterVerifyFailed", ""),
                ("Messages", "MasterImportFailed", ""),
                ("Messages", "MasterStatusFailed", ""),
                ("Messages", "MasterBackupKept", ""),
                ("Forms", "frmWorkbookPassword", "CAPTION"),
                ("Forms", "frmWorkbookPassword", "lblNew"),
                ("Forms", "frmWorkbookPassword", "lblConfirm"),
                ("Forms", "frmWorkbookPassword", "cmdCancel"),
            },
        )
        for row in rows:
            for language in ("english", "french", "portuguese", "indonesian"):
                self.assertTrue(row[language].strip())


if __name__ == "__main__":
    unittest.main()
