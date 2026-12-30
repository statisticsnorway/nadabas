Attribute VB_Name = "NativeUpdate"
Option Explicit
Option Private Module

' Only an explicit ribbon click uses Windows trust services or starts a process.
' Keep this publisher and verification policy aligned with PublisherTrust.cs.
Private Const PUBLISHER As String = "A70F7882B2F9F5C6D23A22C8AEC70211854B9EAF"
Private Const VERIFY_V2 As String = "{00AAC56B-CD44-11D0-8CC2-00C04FC295EE}"

Private Type TrustFile
    Size As Long
    NamePtr As LongPtr
    Handle As LongPtr
    Subject As LongPtr
End Type

Private Type TrustData
    Size As Long
    Policy As LongPtr
    Client As LongPtr
    Ui As Long
    Revocation As Long
    Choice As Long
    FileInfo As LongPtr
    StateAction As Long
    StateHandle As LongPtr
    Url As LongPtr
    Flags As Long
    Context As Long
    Settings As LongPtr
End Type

Private Type ProviderCertPrefix
    Size As Long
    Certificate As LongPtr
End Type

Private Declare PtrSafe Function CreateFileW Lib "kernel32.dll" (ByVal path As LongPtr, ByVal accessMode As Long, ByVal shareMode As Long, ByVal securityAttributes As LongPtr, ByVal creation As Long, ByVal flags As Long, ByVal template As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32.dll" (ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32.dll" (ByVal text As LongPtr, ByRef guid As Byte) As Long
Private Declare PtrSafe Function WinVerifyTrust Lib "wintrust.dll" (ByVal hwnd As LongPtr, ByRef action As Byte, ByRef data As TrustData) As Long
Private Declare PtrSafe Function WTHelperProvDataFromStateData Lib "wintrust.dll" (ByVal state As LongPtr) As LongPtr
Private Declare PtrSafe Function WTHelperGetProvSignerFromChain Lib "wintrust.dll" (ByVal provider As LongPtr, ByVal index As Long, ByVal counterSigner As Long, ByVal counter As Long) As LongPtr
Private Declare PtrSafe Function WTHelperGetProvCertFromChain Lib "wintrust.dll" (ByVal signer As LongPtr, ByVal index As Long) As LongPtr
Private Declare PtrSafe Sub ReadCertPrefix Lib "kernel32.dll" Alias "RtlMoveMemory" (ByRef dest As ProviderCertPrefix, ByVal source As LongPtr, ByVal length As LongPtr)
Private Declare PtrSafe Function CertGetCertificateContextProperty Lib "crypt32.dll" (ByVal certificate As LongPtr, ByVal propertyId As Long, ByRef buffer As Byte, ByRef length As Long) As Long
Private Declare PtrSafe Function ShellExecuteW Lib "shell32.dll" (ByVal hwnd As LongPtr, ByVal verb As LongPtr, ByVal fileName As LongPtr, ByVal parameters As LongPtr, ByVal folder As LongPtr, ByVal show As Long) As LongPtr

Private Function InstallationRoot() As String
    Dim localFolder As String
    Dim folder As Variant
    Dim root As String

    If Not ThisWorkbook.IsAddin Then Exit Function
    localFolder = Environ$("LOCALAPPDATA")
    If Not localFolder Like "[A-Za-z]:\*" Then Exit Function
    For Each folder In Array("\NADABAS\Excel", "\NADABAS-Loader-Test")
        root = localFolder & folder
        If StrComp(ThisWorkbook.FullName, root & "\AddIn\NADABAS.xlam", vbTextCompare) = 0 Then
            InstallationRoot = root
            Exit Function
        End If
    Next folder
End Function

Public Function IsInstalledAddIn() As Boolean
    IsInstalledAddIn = Len(InstallationRoot()) > 0
End Function

Private Function ApprovedSigner(ByVal state As LongPtr) As Boolean
    Dim provider As LongPtr, signer As LongPtr, certPtr As LongPtr
    Dim cert As ProviderCertPrefix
    Dim digest(0 To 19) As Byte
    Dim size As Long, i As Long, thumbprint As String
    Const CERT_SHA1_HASH_PROP_ID As Long = 3

    If state = 0 Then Exit Function
    provider = WTHelperProvDataFromStateData(state)
    If provider = 0 Then Exit Function
    signer = WTHelperGetProvSignerFromChain(provider, 0, 0, 0)
    If signer = 0 Then Exit Function
    certPtr = WTHelperGetProvCertFromChain(signer, 0)
    If certPtr = 0 Then Exit Function
    ReadCertPrefix cert, certPtr, LenB(cert)
    If cert.Size < LenB(cert) Or cert.Certificate = 0 Then Exit Function
    size = 20
    If CertGetCertificateContextProperty(cert.Certificate, CERT_SHA1_HASH_PROP_ID, digest(0), size) = 0 Then Exit Function
    If size <> 20 Then Exit Function
    For i = 0 To UBound(digest)
        thumbprint = thumbprint & Right$("0" & Hex$(digest(i)), 2)
    Next i
    ApprovedSigner = (thumbprint = PUBLISHER)
End Function

Private Function ApprovedHelper(ByVal path As String, ByVal handle As LongPtr) As Boolean
    Dim info As TrustFile, data As TrustData
    Dim action(0 To 15) As Byte

    If CLSIDFromString(StrPtr(VERIFY_V2), action(0)) <> 0 Then Exit Function
    info.Size = LenB(info)
    info.NamePtr = StrPtr(path)
    info.Handle = handle
    data.Size = LenB(data)
    data.Ui = 2 ' WTD_UI_NONE
    data.Revocation = 1 ' WTD_REVOKE_WHOLECHAIN
    data.Choice = 1 ' WTD_CHOICE_FILE
    data.FileInfo = VarPtr(info)
    data.StateAction = 1 ' WTD_STATEACTION_VERIFY
    On Error GoTo ReleaseState
    If WinVerifyTrust(-1, action(0), data) = 0 Then ApprovedHelper = ApprovedSigner(data.StateHandle)
ReleaseState:
    data.StateAction = 2 ' WTD_STATEACTION_CLOSE
    WinVerifyTrust -1, action(0), data
End Function

Public Sub CheckForUpdates()
    Dim root As String, folder As String, helper As String
    Dim handle As LongPtr, launched As Boolean
    Const GENERIC_READ As Long = &H80000000
    Const FILE_SHARE_READ As Long = 1
    Const OPEN_EXISTING As Long = 3

    On Error GoTo Finished
    root = InstallationRoot()
    If Len(root) = 0 Then Exit Sub
    folder = root & "\native"
    helper = folder & "\Nadabas.NativeUpdate.exe"
    handle = CreateFileW(StrPtr(helper), GENERIC_READ, FILE_SHARE_READ, 0, OPEN_EXISTING, 0, 0)
    If handle = -1 Then GoTo Finished
    If ApprovedHelper(helper, handle) Then
        launched = ShellExecuteW(0, StrPtr("open"), StrPtr(helper), StrPtr("check"), StrPtr(folder), vbNormalFocus) > 32
    End If
Finished:
    On Error Resume Next
    If handle <> 0 And handle <> -1 Then CloseHandle handle
    If Not launched Then MsgBox MultiLang.GetMsg("NativeUpdateUnavailable"), vbExclamation, "NADABAS"
End Sub
