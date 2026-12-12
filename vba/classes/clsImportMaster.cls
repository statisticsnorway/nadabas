VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsImportMaster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function ReplaceFile Lib "kernel32" Alias "ReplaceFileW" (ByVal target As LongPtr, ByVal staged As LongPtr, ByVal backup As LongPtr, ByVal flags As Long, ByVal exclude As LongPtr, ByVal reserved As LongPtr) As Long
#Else
Private Declare Function ReplaceFile Lib "kernel32" Alias "ReplaceFileW" (ByVal target As Long, ByVal staged As Long, ByVal backup As Long, ByVal flags As Long, ByVal exclude As Long, ByVal reserved As Long) As Long
#End If

Private masterPath As String
Private openKey As String
Private modifyKey As String
Private targetFormat As Long
Private recommended As Boolean
Private guard As Integer
Private stagePath As String
Private recoveryPath As String

Private Function Inspect(ByVal path As String, ByVal readOnly As Boolean) As Workbook
    Dim security As Long, events As Boolean, alerts As Boolean
    security = Application.AutomationSecurity
    events = Application.EnableEvents
    alerts = Application.DisplayAlerts
    On Error GoTo Restore
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set Inspect = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=readOnly, _
        Password:=openKey, WriteResPassword:=modifyKey, IgnoreReadOnlyRecommended:=True, Notify:=False, AddToMru:=False)
Restore:
    Application.AutomationSecurity = security
    Application.DisplayAlerts = alerts
    Application.EnableEvents = events
End Function

Public Function Prepare(ByVal info As clsWorkBookInfo, ByVal incomingPath As String) As Boolean
    Dim wb As Workbook, opened As Workbook
    Dim needsWrite As Boolean, stamp As Date, bytes As Long
    On Error GoTo Failed
    masterPath = GetFullWorkbookName(info.path & "\" & info.WorkbookName)
    If MultipleFiles Or Len(masterPath) = 0 Then GoTo Failed
    If StrComp(masterPath, incomingPath, vbTextCompare) = 0 Then GoTo Failed
    For Each opened In Workbooks
        If StrComp(opened.Name, GetFilename(masterPath), vbTextCompare) = 0 Then GoTo Failed
        If StrComp(opened.Name, GetFilename(incomingPath), vbTextCompare) = 0 Then GoTo Failed
    Next opened
    If fsFileIsReadOnly(masterPath) Then GoTo Failed
    stamp = FileDateTime(masterPath)
    bytes = FileLen(masterPath)
    Set wb = Inspect(masterPath, True)
    If wb Is Nothing Then
        If Not ChooseWorkbookPassword(GetMsg1("MasterOpenKey", masterPath), openKey, True) Then Exit Function
        Set wb = Inspect(masterPath, True)
        If wb Is Nothing Then GoTo Failed
    End If
    targetFormat = wb.FileFormat
    recommended = wb.ReadOnlyRecommended
    CloseInspection wb
    Set wb = Nothing
    ' A read-only open can hide the write reservation. Verify by opening for editing.
    Set wb = Inspect(masterPath, False)
    If wb Is Nothing Then
        needsWrite = True
    Else
        needsWrite = wb.ReadOnly Or wb.WriteReserved
        CloseInspection wb
        Set wb = Nothing
    End If
    If needsWrite Then
        If Not ChooseWorkbookPassword(GetMsg1("MasterWriteKey", masterPath), modifyKey, True) Then Exit Function
        Set wb = Inspect(masterPath, False)
        If wb Is Nothing Then GoTo Failed
        If wb.ReadOnly Then GoTo Failed
        CloseInspection wb
        Set wb = Nothing
    End If
    ' Hold the verified master against writes while the returned file is being processed.
    Dim number As Integer
    number = FreeFile
    Open masterPath For Binary Access Read Lock Write As #number
    guard = number
    If stamp <> FileDateTime(masterPath) Or bytes <> FileLen(masterPath) Then GoTo Failed
    Prepare = True
    Exit Function
Failed:
    If Not wb Is Nothing Then CloseInspection wb
    ReleaseGuard
    MsgBox GetMsg1("MasterVerifyFailed", masterPath), vbExclamation, "NADABAS"
End Function

Public Function SaveReturned(ByRef incoming As Workbook, ByVal markerName As String) As Boolean
    Dim fso As Object, probe As Workbook, failure As String
    Dim marker As Worksheet, token As String, candidate As String, alerts As Boolean
    alerts = Application.DisplayAlerts
    On Error GoTo Failed
    If guard = 0 Or incoming.FileFormat <> targetFormat Then GoTo Failed
    Set marker = incoming.Worksheets(markerName)
    Set fso = CreateObject("Scripting.FileSystemObject")
    token = GetPath(masterPath) & "NADABAS-" & fso.GetTempName()
    candidate = token & "." & GetFileExtension(masterPath)
    ' Reserve a new name without overwriting a file belonging to another operation.
    fso.CreateTextFile(candidate, False).Close
    stagePath = candidate
    recoveryPath = token & ".previous"
    If fsFileExists(recoveryPath) Then GoTo Failed
    Application.DisplayAlerts = False
    marker.Visible = xlSheetHidden
    marker.Delete
    incoming.Password = openKey
    incoming.WritePassword = modifyKey
    incoming.SaveAs Filename:=stagePath, FileFormat:=targetFormat, Password:=openKey, _
        WriteResPassword:=modifyKey, ReadOnlyRecommended:=recommended, CreateBackup:=False
    If StrComp(incoming.FullName, stagePath, vbTextCompare) <> 0 Or Not incoming.Saved Then GoTo Failed
    incoming.Close SaveChanges:=False
    Set incoming = Nothing
    Application.DisplayAlerts = alerts
    Set probe = Inspect(stagePath, False)
    If probe Is Nothing Then GoTo Failed
    If probe.ReadOnly Or probe.FileFormat <> targetFormat Then GoTo Failed
    If probe.HasPassword <> (Len(openKey) > 0) Or probe.WriteReserved <> (Len(modifyKey) > 0) Then GoTo Failed
    CloseInspection probe
    Set probe = Nothing
    ReleaseGuard
    If ReplaceFile(StrPtr(masterPath), StrPtr(stagePath), StrPtr(recoveryPath), 0, 0, 0) = 0 Then
        failure = "Windows " & CStr(Err.LastDllError)
        If Not fsFileExists(masterPath) And fsFileExists(recoveryPath) Then Name recoveryPath As masterPath
        GoTo Failed
    End If
    SaveReturned = True
    On Error GoTo RetainedBackup
    RemoveTemporaryFile recoveryPath
    Exit Function
RetainedBackup:
    MsgBox GetMsg1("MasterBackupKept", recoveryPath), vbInformation, "NADABAS"
    Exit Function
Failed:
    If Len(failure) = 0 Then failure = Err.Description
    Application.DisplayAlerts = alerts
    On Error Resume Next
    If Not probe Is Nothing Then CloseInspection probe
    If Not incoming Is Nothing Then incoming.Close SaveChanges:=False
    Set incoming = Nothing
    ReleaseGuard
    If fsFileExists(masterPath) Then RemoveTemporaryFile stagePath
    If Len(recoveryPath) > 0 Then
        If fsFileExists(recoveryPath) Then failure = failure & vbCrLf & recoveryPath
    End If
    MsgBox GetMsg1("MasterImportFailed", masterPath) & vbCrLf & failure, vbExclamation, "NADABAS"
End Function

Private Sub CloseInspection(ByVal wb As Workbook)
    Dim events As Boolean, failure As String
    events = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    wb.Close SaveChanges:=False
    Application.EnableEvents = events
    Exit Sub
Failed:
    failure = Err.Description
    Application.EnableEvents = events
    Err.Raise vbObjectError + 740, , failure
End Sub

Private Sub RemoveTemporaryFile(ByVal ownedPath As String)
    If Len(ownedPath) = 0 Then Exit Sub
    If StrComp(GetPath(ownedPath), GetPath(masterPath), vbTextCompare) <> 0 Then Exit Sub
    If StrComp(ownedPath, masterPath, vbTextCompare) = 0 Then Exit Sub
    If fsFileExists(ownedPath) Then
        Kill ownedPath
    End If
End Sub

Private Sub ReleaseGuard()
    If guard <> 0 Then
        Close #guard
        guard = 0
    End If
End Sub

Private Sub Class_Terminate()
    ReleaseGuard
End Sub

