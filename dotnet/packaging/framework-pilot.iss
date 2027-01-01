; Direct registration loads only the signed XLAM. Older installers used an XLL.
#define FrameworkPilot
#define FrameworkVbaHandoff
#if PackageVersion == "6.2.19.2"
  #define NativePilot
#endif
#if (PackageVersion == "6.2.14.4") || (PackageVersion == "6.2.14.5") || defined(NativePilot)
  #define CompactPilot
#endif
#if (PackageVersion == "6.2.13.1") || (PackageVersion == "6.2.14.1") || defined(UpdateHelperHash)
  #define ExcelDistribution
#endif
#define Pilot013WorkbookHash "B51B3689F3391A6951DCB01533D93636BB9EC860FC6ECBE785C070E55EE6789A"
#define Pilot014WorkbookHash "ECF7EC366ED57DAD04B5B1B2A8BBD7FF1B8AED7ED8876A14A2545352DEB34A08"
#ifdef NativePilot
  #define PilotWorkbookHash "6F74863A94D30CF1AFDB843D978C40A0AF245383F783AD16039FFF533B9F3A65"
#elif PackageVersion == "6.2.15.1"
  #define PilotWorkbookHash "B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F"
#elif (PackageVersion == "6.2.14.1") || (PackageVersion == "6.2.14.2") || defined(CompactPilot)
  #define PilotWorkbookHash Pilot014WorkbookHash
#else
  #define PilotWorkbookHash Pilot013WorkbookHash
#endif
#ifdef SmokeTest
  #define FrameworkSmokeExcelState
  #ifdef NativePilot
  #define ProductName "NADABAS Native Installer Smoke"
  #define PackageId "NadabasNativePilotSmoke"
  #define ExcelBase "Software\NADABAS\NativePilotSmoke\Excel"
  #else
  #define ProductName "NADABAS Framework Installer Smoke"
  #define PackageId "NadabasFrameworkPilotSmoke"
  #define ExcelBase "Software\NADABAS\FrameworkPilotSmoke\Excel"
  #endif
#else
  #ifdef ExcelDistribution
    #define ProductName "NADABAS for Excel"
  #else
    #define ProductName "NADABAS Framework Pilot"
  #endif
  #define PackageId "{{422C669C-57F7-4621-9BCC-ED484460CF62}"
  #define ExcelBase "Software\Microsoft\Office\16.0\Excel"
#endif
#ifdef UnsignedBuild
  #define Prefix "UNSIGNED-"
#else
  #define Prefix ""
#endif
[Setup]
AppId={#PackageId}
AppName={#ProductName}
AppVersion={#PackageVersion}
VersionInfoVersion={#PackageVersion}
#ifdef ExcelDistribution
VersionInfoProductVersion={#PackageVersion}
VersionInfoDescription={#ProductName} Setup
UninstallDisplayName={#ProductName}
#endif
AppPublisher=STATISTISK SENTRALBYRA
PrivilegesRequired=lowest
SetupArchitecture=x86
#ifdef ExcelDistribution
DefaultDirName={code:InstallationFolder}
DisableReadyPage=yes
#elif defined(SmokeTest)
DefaultDirName={#SmokeRoot}
#else
DefaultDirName={localappdata}\NADABAS-Loader-Test
#endif
UsePreviousAppDir=no
DisableDirPage=yes
DisableProgramGroupPage=yes
CloseApplications=no
RestartApplications=no
SetupLogging=yes
#ifdef SmokeTest
SetupMutex=NADABAS Framework Installer Smoke-setup
#else
; Also lock the old Setup identity during upgrades.
SetupMutex=NADABAS for Excel-setup,NADABAS Framework Pilot-setup
#endif
OutputDir={#PackageOutput}
#ifdef ExcelDistribution
OutputBaseFilename={#Prefix}NADABAS-{#PackageVersion}-Setup
#else
OutputBaseFilename={#Prefix}NADABAS-Framework-{#PackageVersion}-Setup
#endif
SetupIconFile=assets\nadabas.ico
WizardSmallImageFile=assets\nadabas.png
Compression=lzma2
SolidCompression=yes
#ifndef UnsignedBuild
SignTool=nadabas_setup
SignedUninstaller=yes
#endif
[Files]
#ifdef NativePilot
Source: "{#PayloadDir}\Nadabas.NativeUpdate.exe"; DestDir: "{app}\native"; Flags: ignoreversion
Source: "{#PayloadDir}\bundled\NADABAS.xlam"; DestDir: "{app}\native"; Flags: ignoreversion
Source: "{#PayloadDir}\Nadabas.NativeUpdate.exe.config"; DestDir: "{app}\native"; Flags: ignoreversion
Source: "{#PayloadDir}\Chaos.NaCl.dll"; DestDir: "{app}\native"; Flags: ignoreversion
#else
#ifdef UpdateHelperHash
Source: "{#PayloadDir}\Nadabas.PackageUpdate.exe"; DestDir: "{app}\updater"; Flags: ignoreversion
#endif
#endif
#ifdef ExcelDistribution
Source: "..\..\LICENSE.md"; DestDir: "{app}"; Flags: ignoreversion
#endif
#ifndef NativePilot
Source: "{#PayloadDir}\x86.xll"; DestName: "Nadabas.Startup.xll"; DestDir: "{app}"; Flags: ignoreversion; Check: InstallX86
Source: "{#PayloadDir}\x64.xll"; DestName: "Nadabas.Startup.xll"; DestDir: "{app}"; Flags: ignoreversion; Check: InstallX64
#endif
Source: "{#PayloadDir}\NADABAS.xlam"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#PayloadDir}\x86.txt"; DestDir: "{app}"; DestName: "excel-architecture.txt"; Check: InstallX86; Flags: ignoreversion
Source: "{#PayloadDir}\x64.txt"; DestDir: "{app}"; DestName: "excel-architecture.txt"; Check: InstallX64; Flags: ignoreversion
#if defined(NativePilot) && !defined(SmokeTest)
[Icons]
Name: "{userprograms}\NADABAS\Restore NADABAS"; Filename: "{app}\native\Nadabas.NativeUpdate.exe"; Parameters: "restore"
Name: "{userprograms}\NADABAS\Check for updates"; Filename: "{app}\native\Nadabas.NativeUpdate.exe"; Parameters: "check"
Name: "{userprograms}\NADABAS\Update channel"; Filename: "{app}\native\Nadabas.NativeUpdate.exe"; Parameters: "channel"
Name: "{userstartup}\NADABAS Updates"; Filename: "{app}\native\Nadabas.NativeUpdate.exe"; Parameters: "automatic"
[Run]
Filename: "{app}\native\Nadabas.NativeUpdate.exe"; Parameters: "automatic"; Flags: nowait skipifsilent
#elif defined(CompactPilot) && !defined(SmokeTest)
[Icons]
Name: "{userprograms}\NADABAS\Restore NADABAS"; Filename: "{app}\updater\Nadabas.PackageUpdate.exe"; Parameters: "restore"
#endif
[UninstallDelete]
#ifdef NativePilot
Type: files; Name: "{app}\AddIn\NADABAS.xlam"
Type: dirifempty; Name: "{app}\AddIn"
#endif
#ifdef CompactPilot
Type: files; Name: "{app}\workbook-restore.request"
#endif
Type: files; Name: "{app}\legacy-migration.required"
#ifdef UpdateHelperHash
Type: files; Name: "{app}\download.lock"
Type: files; Name: "{app}\platform-update.lock"
Type: files; Name: "{app}\last-download-check.json"
Type: files; Name: "{app}\skipped-package-version"
Type: files; Name: "{app}\pending-platform-update"
Type: files; Name: "{app}\diagnostics\last-download.json"
Type: dirifempty; Name: "{app}\diagnostics"
#endif
#ifdef ExcelDistribution
[Messages]
FinishedLabelNoIcons=Open Excel and select the NADABAS tab to get started.
#endif
[Code]
const
  OptionsKey = '{#ExcelBase}\Options';
  ManagerKey = '{#ExcelBase}\Add-in Manager';
  BaselineHash = '2F7432B9B04C414337EB1AFEB07E2B93F05E4A5A6D151073FA967A2F7EA89A85';
  PilotWorkbookHash = '{#PilotWorkbookHash}';
var
  RetainedBackup, RegistrationComplete: Boolean;

function FileAttributes(Name: String): Cardinal;
  external 'GetFileAttributesW@kernel32.dll stdcall';
#include "excel-discovery.iss"

function ExcelRegistry: Integer;
begin
  if InstallX86 then Result := HKCU32 else Result := HKCU64;
end;

function LoaderPath: String;
begin
#ifdef NativePilot
  Result := ExpandConstant('{app}\AddIn\NADABAS.xlam');
#else
  Result := ExpandConstant('{app}\Nadabas.Startup.xll');
#endif
end;

#include "excel-registration.iss"
#include "legacy-handoff.iss"
#include "language-selection.iss"

#ifdef ExcelDistribution
function PriorInstallFolder: String;
begin
#ifdef SmokeTest
  Result := ExtractFileDir('{#SmokeRoot}') + '\NADABAS-Loader-Test';
#else
  Result := ExpandConstant('{localappdata}\NADABAS-Loader-Test');
#endif
end;

function RegisteredFolder: String;
begin
  if RegQueryStringValue(HKCU32, ExpandConstant('Software\Microsoft\Windows\CurrentVersion\Uninstall\{#PackageId}_is1'),
      'InstallLocation', Result) then Result := RemoveBackslashUnlessRoot(Result)
  else Result := '';
end;

function InstallationFolder(Param: String): String;
begin
#ifdef SmokeTest
  Result := '{#SmokeRoot}';
#else
  Result := ExpandConstant('{localappdata}\NADABAS\Excel');
#endif
  // Keep the active Excel registration, uninstall log and migration journal together.
  if CompareText(RegisteredFolder, PriorInstallFolder) = 0 then Result := PriorInstallFolder;
end;
#endif

#if PackageVersion == "6.2.14.5"
function IsSignedCompact144(InstalledBook, InstalledDigest: String): Boolean;
var Expected, Helper: String;
begin
  Result := False;
  if CompareText(InstalledBook, '{#Pilot014WorkbookHash}') <> 0 then Exit;
  if InstallX86 then Expected := 'DCAF0150DA55BB1C22AAD36DDBE21CF957A53A129F87F5459544F78588B58AD8'
  else Expected := '3DB1FEB2D4C7D708109E7D9DA1C84B87613ACE5278278836A305308826EFDE06';
  if CompareText(InstalledDigest, Expected) <> 0 then Exit;
  Helper := ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe');
  CheckLocalPath(Helper);
  Result := CompareText(GetSHA256OfFile(Helper),
    '3BF4C20FEFCA93C32F0020978B05D3B766E5019306BE24BE0F072CFCF9CBFF4E') = 0;
end;

// If the per-user uninstall entry is missing, require the original
// Excel registration, installation log and all three signed payload hashes.
function CanRepairCompact144: Boolean;
var Names: TArrayOfString; I: Integer; Value, Book, LogPath: String;
begin
  Result := False;
  LogPath := ExpandConstant('{app}\unins000.dat');
  CheckLocalPath(LogPath);
  if not FileExists(LogPath) then Exit;
  if not RegGetValueNames(ExcelRegistry, OptionsKey, Names) then Exit;
  for I := 0 to GetArrayLength(Names) - 1 do
    if IsOpenName(Names[I]) and RegQueryStringValue(ExcelRegistry, OptionsKey, Names[I], Value)
      and RefersTo(Value, LoaderPath) then begin
      Book := ExpandConstant('{app}\NADABAS.xlam');
      CheckLocalPath(Book);
      CheckLocalPath(LoaderPath);
      Result := IsSignedCompact144(GetSHA256OfFile(Book), GetSHA256OfFile(LoaderPath));
      Exit;
    end;
end;
#endif

#ifdef NativePilot
#include "native-pilot.iss"
#else
procedure VerifyPayload(AllowPreviousPilot: Boolean);
var Digest, PreviousDigest, Pilot112Digest, Pilot113Digest, InstalledDigest, InstalledBook, Workbook: String;
    ApprovedPrevious: Boolean;
begin
  if InstallX86 then begin
    Digest := '{#X86Hash}';
    PreviousDigest := 'E8BF70C4E0843FD97559FF7D42CC34B5C48D5146819694615A7825714BDD7E64';
    Pilot113Digest := 'BA7966D332BDD21F489B4182D8A93EFF0DA3D08DB85B9E352FBD6F47721E007E';
    Pilot112Digest := '2DD8D351FAF67ECE456E000199B8ECCA1761F60B02239BF684753B4EE4D80C69';
  end else begin
    Digest := '{#X64Hash}';
    PreviousDigest := '73F02E427BE230E0D4FE1BCEFCB9400D66DF3BDB7A5123D7F48BF08C60B16A59';
    Pilot113Digest := 'A3552A3BE07C8F86D4B69142D311F01A26BF82D54CB96D8CB6E1D126C3F3C39C';
    Pilot112Digest := 'C49E4786D090980175F3E474374AA28542C73579530F0692405322DC9154536E';
  end;
  Workbook := ExpandConstant('{app}\NADABAS.xlam');
  CheckLocalPath(Workbook);
  CheckLocalPath(LoaderPath);
  InstalledDigest := GetSHA256OfFile(LoaderPath);
  InstalledBook := GetSHA256OfFile(Workbook);
  if (CompareText(InstalledBook, PilotWorkbookHash) = 0) and (CompareText(InstalledDigest, Digest) = 0) then begin
#ifdef UpdateHelperHash
    CheckLocalPath(ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe'));
    if CompareText(GetSHA256OfFile(ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe')), '{#UpdateHelperHash}') <> 0 then
      RaiseException('The NADABAS update helper has changed. Contact IT support.');
#endif
    Exit;
  end;
  ApprovedPrevious := AllowPreviousPilot and (CompareText(InstalledBook, '{#Pilot013WorkbookHash}') = 0) and
    ((CompareText(InstalledDigest, PreviousDigest) = 0) or
    (('{#PackageVersion}' <> '1.1.1') and (CompareText(InstalledDigest, Pilot112Digest) = 0)) or
    (('{#PackageVersion}' <> '1.1.1') and ('{#PackageVersion}' <> '1.1.3') and (CompareText(InstalledDigest, Pilot113Digest) = 0)));
#ifdef UpdateHelperHash
  if AllowPreviousPilot and (CompareText(InstalledBook, '{#Pilot014WorkbookHash}') = 0) then begin
    if InstallX86 then ApprovedPrevious := CompareText(InstalledDigest, '8B075CC4F48E63C6C9AB3625AA6AA6606E36C4F4C45919B566B20F364C6BED38') = 0
    else ApprovedPrevious := CompareText(InstalledDigest, 'FF7AEDA38FB9D879E0419894DCCE9C9A2A7436F83762BB34633B66E7D0A65C0F') = 0;
#if (PackageVersion == "6.2.15.1") || defined(CompactPilot)
#if PackageVersion == "6.2.14.5"
    if not ApprovedPrevious then ApprovedPrevious := IsSignedCompact144(InstalledBook, InstalledDigest);
#endif
    if not ApprovedPrevious then begin
      if InstallX86 then ApprovedPrevious := CompareText(InstalledDigest, '8EA750B901F6467DC9241A7B39E03B535614A0A20AE1459184A2C80504ED1F39') = 0
      else ApprovedPrevious := CompareText(InstalledDigest, '3563D78E82F9B2314AA6893F3A3D8C0E4358A0C02BEA0E95E58FF60B5CC34911') = 0;
      if ApprovedPrevious then begin
        CheckLocalPath(ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe'));
        ApprovedPrevious := CompareText(GetSHA256OfFile(ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe')),
          'EACB666F87B824936BEF06629DF2B4AFDB582B75F425BEA4BC74AA003E165311') = 0;
      end;
    end;
#endif
  end;
#endif
  if not ApprovedPrevious then
    RaiseException('The installed NADABAS files have changed. Contact IT support before replacing them.');
end;
#endif

function PrepareToInstall(var NeedsRestart: Boolean): String;
var Root, Expected: String; Item: TFindRec;
begin
#ifndef SmokeTest
  #ifdef UnsignedBuild
  Result := 'Use the publisher-signed NADABAS Setup for installation in Excel.'; Exit;
  #endif
#endif
#ifdef ExcelDistribution
  Expected := InstallationFolder('');
  if RegKeyExists(HKCU32, ExpandConstant('Software\Microsoft\Windows\CurrentVersion\Uninstall\{#PackageId}_is1')) and
      (CompareText(RegisteredFolder, Expected) <> 0) then begin
    Result := 'Windows has registered NADABAS in another folder. Contact IT support before continuing.'; Exit;
  end;
  if FileExists(PriorInstallFolder + '\.nadabas-version-store') then begin
    Result := 'NADABAS is already installed with managed updates. Contact IT support to change the installation.'; Exit;
  end;
#elif defined(SmokeTest)
  Expected := '{#SmokeRoot}';
#else
  Expected := ExpandConstant('{localappdata}\NADABAS-Loader-Test');
#endif
  Root := ExpandConstant('{app}');
  if CompareText(Root, Expected) <> 0 then begin Result := 'Use the default installation folder.'; Exit; end;
  Result := LanguagePreflight;
  if Result <> '' then Exit;
  Result := ExcelPrerequisiteError(Root);
  if Result <> '' then Exit;
  if not ExcelClosed then begin Result := 'Save your work, close all Excel windows and retry.'; Exit; end;
  try
    CheckLocalPath(Root);
    if FileExists(Root + '\.nadabas-version-store') then
      RaiseException('NADABAS is already installed with managed updates. Contact IT support to change the installation.');
    if DirExists(Root) and FindFirst(Root + '\*', Item) then begin
      try
        repeat
          if (Item.Name <> '.') and (Item.Name <> '..') then begin
            if not RegKeyExists(HKCU32, ExpandConstant('Software\Microsoft\Windows\CurrentVersion\Uninstall\{#PackageId}_is1')) then begin
#ifdef NativePilot
              if not CanRepairNativeSource then
#elif PackageVersion == "6.2.14.5"
              if not CanRepairCompact144 then
#endif
              RaiseException('Another installation or files already exist in ' + Root + '. Contact IT before replacing them.');
            end;
            VerifyPayload(True);
            Break;
          end;
        until not FindNext(Item);
      finally FindClose(Item); end;
    end;
    // An earlier uninstall intentionally kept its backup. A new installation
    // must take its own snapshot of the user's current Excel startup state.
    RetainedBackup := DirExists(BackupDir) and
      not FileExists(Root + '\legacy-migration.required') and not FileExists(Root + '\unins000.exe') and
      not RegKeyExists(HKCU32, ExpandConstant('Software\Microsoft\Windows\CurrentVersion\Uninstall\{#PackageId}_is1'));
    Result := LegacyPreflight;
  except Result := GetExceptionMessage; end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var Failure, Archive: String; Index: Integer;
begin
  if (CurStep = ssInstall) or (CurStep = ssPostInstall) then
    if not ExcelClosed then RaiseException('Close Excel and run Setup again to finish registration.');
  if (CurStep = ssInstall) and RetainedBackup then begin
    Index := 0;
    repeat
      Index := Index + 1;
      Archive := BackupDir + '.retained-' + IntToStr(Index);
    until FileAttributes(Archive) = $FFFFFFFF;
    if not RenameFile(BackupDir, Archive) then RaiseException('Cannot retain the previous migration backup: ' + BackupDir);
    RetainedBackup := False;
  end;
  if CurStep <> ssPostInstall then Exit;
#ifdef NativePilot
  PrepareNativeWorkbook;
#endif
  VerifyPayload(False);
  Failure := LegacyPreflight;
  if Failure <> '' then RaiseException(Failure);
  SaveSelectedLanguage;
#ifdef NativePilot
  if not ReplacePreviousRegistration then
#endif
    if not SwitchLegacy then RegisterLoader;
  RegistrationComplete := True;
end;

function GetCustomSetupExitCode: Integer;
begin
  Result := 0;
  if not RegistrationComplete then Result := 1;
end;

function InitializeUninstall: Boolean;
var Failure: String;
begin
  Result := False;
  try
    if not ExcelClosed then RaiseException('Save your work and close Excel before uninstalling.');
    if not LoadStringFromFile(ExpandConstant('{app}\excel-architecture.txt'), SelectedArchitecture) or
      ((SelectedArchitecture <> 'x86') and (SelectedArchitecture <> 'x64')) then
      RaiseException('Cannot verify the installed Excel architecture. Contact IT.');
    VerifyPayload(False);
    if DirExists(BackupDir) or FileExists(ExpandConstant('{app}\legacy-migration.required')) then begin
      Failure := LegacyPreflight;
      if Failure <> '' then RaiseException(Failure);
    end;
    Result := True;
  except SuppressibleMsgBox(GetExceptionMessage, mbError, MB_OK, IDOK); end;
end;

procedure CurUninstallStepChanged(CurStep: TUninstallStep);
#ifdef CompactPilot
var Cache, Archive: String; N: Integer;
#endif
begin
  if CurStep <> usUninstall then Exit;
  if not ExcelClosed then RaiseException('Close Excel before uninstalling.');
#ifdef CompactPilot
  Cache := ExpandConstant('{app}\workbook-updates');
  if DirExists(Cache) then begin
    CheckLocalPath(Cache);
    N := 0;
    repeat
      N := N + 1;
      Archive := ExpandConstant('{app}') + '-retained-workbooks-' + IntToStr(N);
    until FileAttributes(Archive) = $FFFFFFFF;
    if not RenameFile(Cache, Archive) then RaiseException('Close Excel before uninstalling NADABAS.');
  end;
#endif
  RestoreLegacy;
  RemoveExactRegistration(LoaderPath);
end;
