function ExcelClosed: Boolean;
var Locator, Service, Processes: Variant;
begin
  Result := False;
#ifdef FrameworkSmokeExcelState
  // Only the isolated Framework installer and its matching uninstaller compile this fixture.
  if ExpandConstant('{param:TESTEXCELSTATE|}') = 'closed' then begin Result := True; Exit; end;
  if ExpandConstant('{param:TESTEXCELSTATE|}') = 'open' then Exit;
#endif
  try
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Service := Locator.ConnectServer('', 'root\CIMV2');
    Processes := Service.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''EXCEL.EXE''');
    Result := Processes.Count = 0;
  except
    Log('Unable to verify that Excel is closed; refusing to modify installation.');
  end;
end;

function IsOpenName(const Name: String): Boolean;
var I: Integer;
begin
  Result := False;
  if CompareText(Copy(Name, 1, 4), 'OPEN') <> 0 then Exit;
  for I := 5 to Length(Name) do
    if (Name[I] < '0') or (Name[I] > '9') then Exit;
  Result := True;
end;

function RefersTo(const Value, Path: String): Boolean;
begin
  Result := (CompareText(Value, Path) = 0) or
    (CompareText(Value, '"' + Path + '"') = 0) or
    (CompareText(Value, '/R "' + Path + '"') = 0);
end;

procedure RemoveExactRegistration(const Path: String);
var Names: TArrayOfString; I: Integer; Value: String;
begin
  if RegGetValueNames(ExcelRegistry, OptionsKey, Names) then
    for I := 0 to GetArrayLength(Names) - 1 do
      if IsOpenName(Names[I]) then
        if RegQueryStringValue(ExcelRegistry, OptionsKey, Names[I], Value) then
          if RefersTo(Value, Path) then
            if not RegDeleteValue(ExcelRegistry, OptionsKey, Names[I]) then RaiseException('Cannot remove the NADABAS startup entry in Excel.');
  if RegValueExists(ExcelRegistry, ManagerKey, Path) then
    if not RegDeleteValue(ExcelRegistry, ManagerKey, Path) then RaiseException('Cannot remove the NADABAS add-in entry in Excel.');
end;

procedure RegisterLoader;
var Name, Value: String; I: Integer; Names: TArrayOfString; Found: Boolean;
begin
  Found := False;
  if RegGetValueNames(ExcelRegistry, OptionsKey, Names) then
    for I := 0 to GetArrayLength(Names) - 1 do
      if IsOpenName(Names[I]) then
        if RegQueryStringValue(ExcelRegistry, OptionsKey, Names[I], Value) then
          if RefersTo(Value, LoaderPath) then Found := True;
  if not Found then begin
    I := 0;
    repeat
      if I = 0 then Name := 'OPEN' else Name := 'OPEN' + IntToStr(I);
      I := I + 1;
    until not RegValueExists(ExcelRegistry, OptionsKey, Name);
    if not RegWriteStringValue(ExcelRegistry, OptionsKey, Name, '/R "' + LoaderPath + '"') then
      RaiseException('Cannot register NADABAS for Excel startup.');
  end;
  Log('NADABAS registered for next Excel startup.');
end;
