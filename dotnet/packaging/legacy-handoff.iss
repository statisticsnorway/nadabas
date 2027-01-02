// A handoff switches one REG_SZ startup entry for the standard per-user add-in.
// The journal and old file remain available after uninstall.
function ReadValueInfo(Key: Cardinal; SubKey, Name: String; Flags: Cardinal;
  var Kind: Cardinal; Data: Integer; var Bytes: Cardinal): Integer;
  external 'RegGetValueW@advapi32.dll stdcall';

function PlainString(const Name: String): Boolean;
var Kind, Bytes, Flags: Cardinal;
begin
  Bytes := 0;
  if ExcelRegistry = HKCU32 then Flags := $00020002 else Flags := $00010002;
  Result := (ReadValueInfo($80000001, OptionsKey, Name, Flags, Kind, 0, Bytes) = 0) and (Kind = 1);
end;

function LocalDriveType(Path: String): Cardinal;
  external 'GetDriveTypeW@kernel32.dll stdcall';

function OldAddin: String;
begin
#ifdef SmokeTest
  Result := ExtractFileDir(ExpandConstant('{app}')) + '\profile\AddIns\NADABAS.XLAM';
#else
  Result := ExpandConstant('{userappdata}\Microsoft\AddIns\NADABAS.XLAM');
#endif
end;

function BackupDir: String;
begin
  Result := ExpandConstant('{app}') + '-legacy-backup';
end;

function LoaderEntry: String;
begin
  Result := '/R "' + LoaderPath + '"';
end;

procedure CheckLocalPath(Path: String);
var Parent: String; Attr: Cardinal;
begin
  if (Length(Path) < 3) or (Copy(Path, 2, 2) <> ':\') or
    (LocalDriveType(ExtractFileDrive(Path) + '\') <> 3) then
    RaiseException('Legacy migration requires a local fixed drive.');
  while Length(Path) > 3 do begin
    Attr := FileAttributes(Path);
    if (Attr <> $FFFFFFFF) and ((Attr and $400) <> 0) then
      RaiseException('Legacy migration requires a path without filesystem links.');
    Parent := ExtractFileDir(Path);
    if Parent = Path then Break;
    Path := Parent;
  end;
end;

function KnownLegacyDigest(const Digest: String): Boolean;
begin
  Result := Digest = BaselineHash;
#ifdef FrameworkPilot
  Result := Result or (Digest = PilotWorkbookHash) or (Digest = '{#Pilot013WorkbookHash}') or (Digest = '{#Pilot014WorkbookHash}') or
    (Digest = '79F8942227815F0B47BC99AEE6BF82417D94C25C32EB6657CCF0B08B7514FC40');
#endif
#ifdef FrameworkVbaHandoff
  Result := Result or (Digest = '4EDE5EB48411FB2F7DFC452E8E0FA68591469D4C08D368139CDEB0A19C7A68A4');
#endif
end;

function LegacyFileDigest(const Path: String): String;
begin
  CheckLocalPath(Path);
  if not FileExists(Path) then RaiseException('Missing migration file: ' + Path);
  Result := UpperCase(GetSHA256OfFile(Path));
#ifndef FrameworkPilot
  if KnownLegacyDigest(Result) then Exit;
  if Result = '4EDE5EB48411FB2F7DFC452E8E0FA68591469D4C08D368139CDEB0A19C7A68A4' then
    RaiseException('This Setup does not include the NADABAS 6.02.011 add-in. Keep using your current installation: ' + Path);
  RaiseException('Setup cannot migrate this NADABAS file automatically: ' + Path);
#endif
end;

function RefersToLegacy(const Value: String): Boolean;
begin
  Result := RefersTo(Value, OldAddin);
#ifdef FrameworkPilot
  if not Result then Result := RefersTo(Value, 'NADABAS.XLAM');
#endif
end;

procedure RequireLegacyHash(const Path, Expected: String);
begin
  if LegacyFileDigest(Path) <> Expected then
    RaiseException('The NADABAS file differs from the original migration backup: ' + Path);
end;

procedure ReadBackup(var Slot, Original, Digest: String);
var Lines: TArrayOfString; Path: String;
#ifdef FrameworkPilot
  Marker: AnsiString;
#endif
begin
  Path := BackupDir + '\registration.txt';
  CheckLocalPath(Path);
  if not LoadStringsFromFile(Path, Lines) then RaiseException('Cannot read legacy registration backup.');
  if GetArrayLength(Lines) = 3 then begin
    if Lines[0] <> 'NADABAS legacy registration v1 REG_SZ' then
      RaiseException('Unrecognized legacy registration backup.');
    Digest := BaselineHash;
  end else if GetArrayLength(Lines) = 4 then begin
    Digest := Lines[3];
    if Lines[0] = 'NADABAS legacy registration v2 REG_SZ' then begin
      if not KnownLegacyDigest(Digest) then RaiseException('Unrecognized legacy backup digest.');
    end
#ifdef FrameworkPilot
    else if Lines[0] = 'NADABAS legacy registration v3 REG_SZ local original' then begin
      // Only the bytes already registered on this PC qualify for this handoff.
      // The catalog for the installed pilot workbook is independent.
      if KnownLegacyDigest(Digest) then RaiseException('Invalid local-original journal.');
    end
#endif
    else RaiseException('Unrecognized legacy registration backup.');
  end else RaiseException('Invalid legacy registration backup.');
  if not IsOpenName(Lines[1]) or not RefersToLegacy(Lines[2]) then
    RaiseException('Unrecognized legacy registration backup.');
#ifdef FrameworkPilot
  if FileExists(ExpandConstant('{app}\legacy-migration.required')) then begin
    if not LoadStringFromFile(ExpandConstant('{app}\legacy-migration.required'), Marker) then
      RaiseException('Cannot read the current migration record.');
    if KnownLegacyDigest(Digest) then begin
      if Marker <> '1' then RaiseException('The migration record differs from its original backup.');
    end else if Marker <> '3 ' + UpperCase(GetSHA256OfFile(Path)) then
      RaiseException('The local add-in registration backup has changed. Keep the current installation and contact IT.');
  end;
#endif
  RequireLegacyHash(BackupDir + '\NADABAS.XLAM', Digest);
  Slot := Lines[1]; Original := Lines[2];
end;

function OurPayload(const Value: String): Boolean;
#ifdef FrameworkPilot
begin
  Result := False;
end;
#else
var Slots: TArrayOfString; I: Integer; Path: String;
begin
  Result := False;
  SetArrayLength(Slots, 9);
  Slots[0] := 'slot-a';
  Slots[1] := 'slot-b';
  Slots[2] := 'slot-test602006';
  Slots[3] := 'slot-test602007';
  Slots[4] := 'slot-test602008';
  Slots[5] := 'slot-beta602006';
  Slots[6] := 'slot-beta602006b';
  Slots[7] := 'slot-demo602006';
  Slots[8] := 'slot-fix602009';
  for I := 0 to GetArrayLength(Slots) - 1 do begin
    Path := ExpandConstant('{app}') + '\versions\' + Slots[I] + '\NADABAS.TEST.' + Slots[I] + '.xlam';
    if RefersTo(Value, Path) then begin Result := True; Exit; end;
  end;
end;
#endif

function PreviousLoader(const Value: String): Boolean;
begin
#ifdef NativePilot
  Result := RefersTo(Value, ExpandConstant('{app}\Nadabas.Startup.xll'));
#elif defined(FrameworkPilot)
  Result := False;
#else
  Result := RefersTo(Value, ExpandConstant('{app}\Nadabas.Loader.Test.xll'));
#endif
end;

procedure FindLegacy(var Slot, Original: String);
var Names: TArrayOfString; I, Loaders: Integer; Value: String;
begin
  Slot := ''; Original := ''; Loaders := 0;
  if not RegKeyExists(ExcelRegistry, OptionsKey) then Exit;
  if not RegGetValueNames(ExcelRegistry, OptionsKey, Names) then RaiseException('Cannot inspect Excel startup entries.');
  for I := 0 to GetArrayLength(Names) - 1 do begin
    if IsOpenName(Names[I]) and RegQueryStringValue(ExcelRegistry, OptionsKey, Names[I], Value) then begin
      if RefersToLegacy(Value) then begin
        if (Slot <> '') or not PlainString(Names[I]) then RaiseException('Ambiguous legacy Excel startup registration.');
        Slot := Names[I]; Original := Value;
      end else if RefersTo(Value, LoaderPath) or PreviousLoader(Value) then
        Loaders := Loaders + 1
      else if not OurPayload(Value) and (Pos('NADABAS', UpperCase(Value)) > 0) and
        ((Pos('.XLA', UpperCase(Value)) > 0) or (Pos('.XLL', UpperCase(Value)) > 0)) then
        RaiseException('Excel has a NADABAS startup entry that Setup cannot migrate automatically.' + #13#10 +
          Names[I] + ': ' + Value + #13#10#13#10 +
          'Review the entry under File > Options > Add-ins in Excel, or give these details to your IT administrator.');
    end;
  end;
  if (Loaders > 1) or ((Slot <> '') and (Loaders <> 0)) then RaiseException('Multiple NADABAS startup entries require review.');
end;

procedure RequireEntry(const Slot, Expected: String);
var Value: String;
begin
  if not PlainString(Slot) or not RegQueryStringValue(ExcelRegistry, OptionsKey, Slot, Value) or
    (Value <> Expected) then RaiseException('The Excel startup registration changed. Review it before continuing.');
end;

#ifdef FrameworkPilot
procedure CheckRelativeLibrary(const Original: String); forward;
#endif

procedure CheckRestore(var Slot, Original: String);
var Value, Digest: String;
begin
  ReadBackup(Slot, Original, Digest);
#ifdef FrameworkPilot
  CheckRelativeLibrary(Original);
#endif
  if not PlainString(Slot) or not RegQueryStringValue(ExcelRegistry, OptionsKey, Slot, Value) or
    ((Value <> LoaderEntry) and (Value <> Original) and
      not PreviousLoader(Value)) then RaiseException('Legacy rollback conflicts with the current startup registration.');
  CheckLocalPath(OldAddin);
  if not KnownLegacyDigest(Digest) and (Value <> Original) and
    not FileExists(ExpandConstant('{app}\legacy-migration.required')) then
    RaiseException('Restore the current migration record before changing Excel startup.');
  if FileExists(OldAddin) then RequireLegacyHash(OldAddin, Digest)
  else if not KnownLegacyDigest(Digest) then
    RaiseException('The original local add-in is missing. Restore it from ' + BackupDir +
      ' to ' + OldAddin + ' before returning to the previous Excel startup.');
end;

#ifdef FrameworkPilot
procedure CheckRelativeLibrary(const Original: String);
var Names: TArrayOfString; I: Integer; ExcelPath, Candidate: String; View: Cardinal;
begin
  if not RefersTo(Original, 'NADABAS.XLAM') then Exit;
  if RegKeyExists(ExcelRegistry, ManagerKey) then begin
    if not RegGetValueNames(ExcelRegistry, ManagerKey, Names) then RaiseException('Cannot inspect the Excel add-in library.');
    for I := 0 to GetArrayLength(Names) - 1 do
      if (CompareText(ExtractFileName(Names[I]), 'NADABAS.XLAM') = 0) and
        (CompareText(Names[I], OldAddin) <> 0) then
        RaiseException('The relative NADABAS startup entry also matches an add-in library entry: ' + Names[I]);
  end;
  for I := 0 to 1 do begin
    if (I = 0) or IsWin64 then begin
      if I = 0 then View := HKLM32 else View := HKLM64;
      if RegQueryStringValue(View, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', '', ExcelPath) then begin
        Candidate := ExtractFileDir(ExcelPath) + '\Library\NADABAS.XLAM';
        if FileExists(Candidate) then RaiseException('The relative NADABAS startup entry also matches ' + Candidate);
      end;
    end;
  end;
end;
#endif

procedure ReviewStartupFolder(const Path: String);
var Item: TFindRec; Ext: String;
begin
  if Path = '' then Exit;
  CheckLocalPath(Path);
  if FindFirst(AddBackslash(Path) + '*', Item) then begin
    try
      repeat
        Ext := UpperCase(ExtractFileExt(Item.Name));
        if (Pos('NADABAS', UpperCase(Item.Name)) > 0) and
          ((Ext = '.XLA') or (Ext = '.XLAM') or (Ext = '.XLSM') or (Ext = '.XLL')) then
          RaiseException('Review this NADABAS file in the Excel startup folder before installing: ' +
            AddBackslash(Path) + Item.Name);
      until not FindNext(Item);
    finally FindClose(Item); end;
  end;
end;

function LegacyPreflight: String;
var Slot, Original, StoredSlot, StoredOriginal, Path: String;
#ifdef FrameworkPilot
  Digest: String;
#endif
begin
  Result := '';
  try
#ifdef SmokeTest
    ReviewStartupFolder(ExtractFileDir(ExpandConstant('{app}')) + '\profile\XLSTART');
#else
    ReviewStartupFolder(ExpandConstant('{userappdata}\Microsoft\Excel\XLSTART'));
    if RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', '', Path) then
      ReviewStartupFolder(ExtractFileDir(Path) + '\XLSTART');
    if IsWin64 then
      if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', '', Path) then
        ReviewStartupFolder(ExtractFileDir(Path) + '\XLSTART');
#endif
    if RegQueryStringValue(ExcelRegistry, OptionsKey, 'AltStartup', Path) then ReviewStartupFolder(Path);
    FindLegacy(Slot, Original);
#ifdef FrameworkPilot
    CheckRelativeLibrary(Original);
#endif
    CheckLocalPath(BackupDir);
    if DirExists(BackupDir) then begin
#ifdef FrameworkPilot
      if RetainedBackup then
        ReadBackup(StoredSlot, StoredOriginal, Digest)
      else begin
#endif
      CheckRestore(StoredSlot, StoredOriginal);
      if (Slot <> '') and ((Slot <> StoredSlot) or (Original <> StoredOriginal)) then
        RaiseException('The legacy registration differs from the saved migration.');
#ifdef FrameworkPilot
      end;
#endif
    end else if FileExists(ExpandConstant('{app}\legacy-migration.required')) then
      RaiseException('Restore the missing legacy migration backup before continuing.');
    if Slot <> '' then LegacyFileDigest(OldAddin);
  except
    Result := GetExceptionMessage;
  end;
end;

function MoveNewBackup(Source, Destination: String): Boolean;
  external 'MoveFileW@kernel32.dll stdcall';

procedure CommitBackupDirectory(const Staging, Destination: String);
var Attempt, ErrorCode: Integer;
begin
  for Attempt := 1 to 12 do begin
    if MoveNewBackup(Staging, Destination) then Exit;
    ErrorCode := DLLGetLastError;
    if DirExists(Destination) or not DirExists(Staging) then Break;
    if (ErrorCode <> 5) and (ErrorCode <> 32) and (ErrorCode <> 33) then Break;
    Sleep(200);
  end;
  RaiseException('Cannot commit the legacy backup (Windows ' + IntToStr(ErrorCode) + '). Close Excel and retry Setup.');
end;

function SwitchLegacy: Boolean;
var Slot, Original, Staging, CurrentSlot, CurrentValue, Digest, BackupDigest, MarkerPath: String; Lines: TArrayOfString; Attempt: Integer;
  Marker: AnsiString;
begin
  Result := False;
  FindLegacy(Slot, Original);
  if Slot = '' then Exit;
  Digest := LegacyFileDigest(OldAddin);
  if not DirExists(BackupDir) then begin
    Staging := BackupDir + '.preparing';
    // An interrupted copy has never switched registration. Leave it available
    // for inspection and build the next backup in a fresh sibling directory.
    Attempt := 0;
    while DirExists(Staging) do begin
      Attempt := Attempt + 1;
      Staging := BackupDir + '.preparing-' + IntToStr(Attempt);
    end;
    CheckLocalPath(Staging);
    if not CreateDir(Staging) then RaiseException('Cannot create a new migration backup.');
    if not CopyFile(OldAddin, Staging + '\NADABAS.XLAM', True) then RaiseException('Cannot back up the old add-in.');
    RequireLegacyHash(Staging + '\NADABAS.XLAM', Digest);
    if Digest = BaselineHash then begin
      SetArrayLength(Lines, 3);
      Lines[0] := 'NADABAS legacy registration v1 REG_SZ';
    end else begin
      SetArrayLength(Lines, 4);
      Lines[0] := 'NADABAS legacy registration v2 REG_SZ';
#ifdef FrameworkPilot
      if not KnownLegacyDigest(Digest) then
        Lines[0] := 'NADABAS legacy registration v3 REG_SZ local original';
#endif
      Lines[3] := Digest;
    end;
    Lines[1] := Slot; Lines[2] := Original;
    if not SaveStringsToUTF8File(Staging + '\registration.txt', Lines, False) then RaiseException('Cannot save migration metadata.');
    CommitBackupDirectory(Staging, BackupDir);
  end;
  ReadBackup(CurrentSlot, CurrentValue, BackupDigest);
  if (CurrentSlot <> Slot) or (CurrentValue <> Original) or (BackupDigest <> Digest) then
    RaiseException('Legacy backup does not match this registration.');
  Marker := '1';
  MarkerPath := ExpandConstant('{app}\legacy-migration.required');
#ifdef FrameworkPilot
  if not KnownLegacyDigest(Digest) then Marker := '3 ' + UpperCase(GetSHA256OfFile(BackupDir + '\registration.txt'));
  // Commit the marker before changing OPEN. Retries can reuse the journal
  // after an interrupted write without interpreting a partial marker.
  if not FileExists(MarkerPath) then begin
    Attempt := 0;
    repeat
      Attempt := Attempt + 1;
      Staging := BackupDir + '\marker-' + IntToStr(Attempt) + '.preparing';
    until FileAttributes(Staging) = $FFFFFFFF;
    if not SaveStringToFile(Staging, Marker, False) or not RenameFile(Staging, MarkerPath) then
      RaiseException('Cannot commit the migration record. Close Excel and retry Setup.');
  end;
#else
  if not SaveStringToFile(MarkerPath, Marker, False) then RaiseException('Cannot record legacy migration.');
#endif
  if not ExcelClosed then RaiseException('Close Excel and retry migration.');
#ifdef FrameworkPilot
  CheckRelativeLibrary(Original);
  FindLegacy(CurrentSlot, CurrentValue);
  if (CurrentSlot <> Slot) or (CurrentValue <> Original) then RaiseException('Excel startup changed during migration.');
#endif
  RequireLegacyHash(OldAddin, Digest);
  RequireEntry(Slot, Original);
  if not RegWriteStringValue(ExcelRegistry, OptionsKey, Slot, LoaderEntry) then RaiseException('Cannot register NADABAS to start with Excel.');
  Result := True;
end;

procedure RestoreLegacy;
var Slot, Original, Digest: String;
begin
  if not DirExists(BackupDir) and not FileExists(ExpandConstant('{app}\legacy-migration.required')) then Exit;
  CheckRestore(Slot, Original);
  if not FileExists(OldAddin) then begin
    ReadBackup(Slot, Original, Digest);
    if not KnownLegacyDigest(Digest) then RaiseException('The original local add-in must be present to restore its registration.');
    if not CopyFile(BackupDir + '\NADABAS.XLAM', OldAddin, True) then RaiseException('Cannot restore the legacy add-in.');
  end;
  CheckRestore(Slot, Original);
  if not RegWriteStringValue(ExcelRegistry, OptionsKey, Slot, Original) then RaiseException('Cannot restore legacy startup registration.');
end;
