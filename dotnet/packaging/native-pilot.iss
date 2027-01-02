// Direct Excel registration. Only the off-process updater manages the active copy.
function NativeHelper: String;
begin
  Result := ExpandConstant('{app}\native\Nadabas.NativeUpdate.exe');
end;

procedure RequireNativeFile(const Path, Digest: String);
begin
  CheckLocalPath(Path);
  if not FileExists(Path) or (CompareText(GetSHA256OfFile(Path), Digest) <> 0) then
    RaiseException('Cannot verify a NADABAS installation component: ' + Path);
end;

function CanRepairNativeSource: Boolean;
var Names: TArrayOfString; I: Integer; Value: String;
begin
  Result := False;
  if not FileExists(ExpandConstant('{app}\unins000.dat')) then Exit;
  if not RegGetValueNames(ExcelRegistry, OptionsKey, Names) then Exit;
  for I := 0 to GetArrayLength(Names) - 1 do
    if IsOpenName(Names[I]) and RegQueryStringValue(ExcelRegistry, OptionsKey, Names[I], Value) and
       (PreviousLoader(Value) or RefersTo(Value, LoaderPath)) then begin Result := True; Exit; end;
end;

procedure VerifyNativeTools;
begin
  RequireNativeFile(ExpandConstant('{app}\NADABAS.xlam'), PilotWorkbookHash);
  RequireNativeFile(ExpandConstant('{app}\native\NADABAS.xlam'), '{#BundledHash}');
  RequireNativeFile(NativeHelper, '{#UpdateHelperHash}');
  RequireNativeFile(NativeHelper + '.config', '{#ConfigHash}');
  RequireNativeFile(ExpandConstant('{app}\native\Chaos.NaCl.dll'), '{#ChaosHash}');
end;

const
  PreviousBundle = '404F970BA7DD61E674AE1CA9D0FD1C823EF3A78AE8EBF1A4154F4005C6EF2139';
  Helper146 = '63FE8FABD62BFC92089768E915D87C89EA111C37BF4215833A0DC985B4FD2885';
  Helper161 = '6B011509980A1576C0F408B466842080E7D8FBE434934CAF3D9AD430B9BAC963';
  Helper191 = '2292EA461BD9264B3C184B1DE41244CD66CF3E5612A293A8AAFA302A8BDA4EF1';
  Helper163 = '60581BF605C3B854D97DFDCA1A76CB09241CFFD6D53C2B27190159F7EB293F7C';

procedure VerifyPayload(AllowPrevious: Boolean);
var Xll, Digest, First, Repair, HelperDigest, Bundle: String; Code: Integer;
begin
  Bundle := ExpandConstant('{app}\native\NADABAS.xlam');
  CheckLocalPath(LoaderPath);
  CheckLocalPath(NativeHelper);
  CheckLocalPath(ExpandConstant('{app}\native\Chaos.NaCl.dll'));
  CheckLocalPath(Bundle);
  if AllowPrevious and not FileExists(NativeHelper) and not FileExists(LoaderPath) then begin
    RequireNativeFile(ExpandConstant('{app}\NADABAS.xlam'), '{#Pilot014WorkbookHash}');
    if FileExists(Bundle) then RaiseException('Unexpected NADABAS files. Contact IT support.');
    Xll := ExpandConstant('{app}\Nadabas.Startup.xll');
    CheckLocalPath(Xll);
    if InstallX86 then begin
      First := 'DCAF0150DA55BB1C22AAD36DDBE21CF957A53A129F87F5459544F78588B58AD8';
      Repair := 'DE97FC822C1C8CAC526E18F7FF786FFE89995BEBBB457AFDACAEA2D670580009';
    end else begin
      First := '3DB1FEB2D4C7D708109E7D9DA1C84B87613ACE5278278836A305308826EFDE06';
      Repair := '3AD0327E9BE9F33F49105A4DDB3455E971440BC4368DDEC5429917657C2F79C4';
    end;
    Digest := UpperCase(GetSHA256OfFile(Xll));
    if Digest = First then
      RequireNativeFile(ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe'),
        '3BF4C20FEFCA93C32F0020978B05D3B766E5019306BE24BE0F072CFCF9CBFF4E')
    else if Digest = Repair then
      RequireNativeFile(ExpandConstant('{app}\updater\Nadabas.PackageUpdate.exe'),
        '7390A773320E4BB5834D45908192BB6F1925660F683CCFFBBFB1B7978DBA6B88')
    else RaiseException('Cannot verify the installed NADABAS startup file.');
    Exit;
  end;
  HelperDigest := UpperCase(GetSHA256OfFile(NativeHelper));
  if AllowPrevious and ((HelperDigest = Helper146) or (HelperDigest = Helper161) or
     (HelperDigest = Helper163)) then begin
    RequireNativeFile(ExpandConstant('{app}\NADABAS.xlam'), '{#Pilot014WorkbookHash}');
    if HelperDigest <> Helper146 then RequireNativeFile(Bundle, PreviousBundle)
    else if FileExists(Bundle) then RaiseException('Unexpected NADABAS files. Contact IT support.');
    RequireNativeFile(NativeHelper + '.config', '051099983B896673909E01A1F631B6652ABB88DA95C9F06F3EFEF4BE033091FA');
    RequireNativeFile(ExpandConstant('{app}\native\Chaos.NaCl.dll'), '9C8E85AB35214F1684F1A9CF80098AAC0AF643976B353B067C841D852AB44E7B');
  end else if AllowPrevious and (HelperDigest = Helper191) then begin
    RequireNativeFile(ExpandConstant('{app}\NADABAS.xlam'), PilotWorkbookHash);
    RequireNativeFile(Bundle, '{#BundledHash}');
    RequireNativeFile(NativeHelper + '.config', '{#ConfigHash}');
    RequireNativeFile(ExpandConstant('{app}\native\Chaos.NaCl.dll'), '{#ChaosHash}');
  end else VerifyNativeTools;
  Digest := UpperCase(GetSHA256OfFile(LoaderPath));
  if (Digest <> PilotWorkbookHash) and (Digest <> '{#BundledHash}') and
     (Digest <> '{#Pilot014WorkbookHash}') and (Digest <> PreviousBundle) and
     (Digest <> '34756EF3706C6EB40C1B5F6CCF81F673376508289AB842C165D9FE03FF846A30') and
     (Digest <> 'B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F') then begin
    // Both pinned helpers support catalog verification.
    if not (AllowPrevious and ((HelperDigest = Helper163) or (HelperDigest = Helper191))) then VerifyNativeTools;
    if not Exec(NativeHelper, 'verify-installed', '', SW_HIDE, ewWaitUntilTerminated, Code) or (Code <> 0) then
      RaiseException('Cannot verify the active Excel add-in.');
  end;
end;

procedure PrepareNativeWorkbook;
var Code: Integer;
begin
  VerifyNativeTools;
  if not Exec(NativeHelper, 'install', '', SW_HIDE, ewWaitUntilTerminated, Code) or (Code <> 0) then
    RaiseException('Cannot prepare the signed Excel add-in. Close Excel and retry Setup.');
  if not ExcelClosed then RaiseException('Close Excel and retry Setup.');
end;

function ReplacePreviousRegistration: Boolean;
var Names: TArrayOfString; I: Integer; Value: String;
begin
  Result := False;
  if not RegKeyExists(ExcelRegistry, OptionsKey) then Exit;
  if not RegGetValueNames(ExcelRegistry, OptionsKey, Names) then RaiseException('Cannot inspect Excel startup.');
  for I := 0 to GetArrayLength(Names) - 1 do
    if IsOpenName(Names[I]) and RegQueryStringValue(ExcelRegistry, OptionsKey, Names[I], Value) and
       PreviousLoader(Value) then begin
      RequireEntry(Names[I], Value);
      if not RegWriteStringValue(ExcelRegistry, OptionsKey, Names[I], LoaderEntry) then
        RaiseException('Cannot register the Excel add-in.');
      Result := True;
      Exit;
    end;
end;
