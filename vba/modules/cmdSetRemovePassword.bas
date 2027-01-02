Attribute VB_Name = "cmdSetRemovePassword"
Option Explicit
Option Private Module

Public Function ChooseWorkbookPassword(ByVal purpose As String, ByRef chosen As String, Optional ByVal current As Boolean = False) As Boolean
    Dim dialog As New frmWorkbookPassword
    ChooseWorkbookPassword = dialog.Choose(purpose, chosen, current)
    Unload dialog
End Function

Public Function EnsureWorkbookPassword(ByVal wb As Workbook) As Boolean
    Dim chosen As String
    If Usersettings.PasswordOnWB And Not wb.HasPassword Then
        If wb.ReadOnly Then Exit Function
        If Not ChooseWorkbookPassword(GetMsg1("FilePassFor", wb.Name), chosen) Then Exit Function
        wb.Password = chosen
        wb.Save
        If Not wb.Saved Or Not wb.HasPassword Then Exit Function
    End If
    EnsureWorkbookPassword = True
End Function

Public Sub SetPasswordOnAllWorkbooks()
    Dim chosen As String, fileName As String, completed As Long
    Dim previousNoTest As Boolean, changing As Workbook, opened As Workbook
    Dim info As clsWorkBookInfo, failure As String
    If Not isAdministrator Then Exit Sub
    If MsgBox(GetMsg("M143A") & vbCrLf & GetMsg("M143B"), vbYesNo) <> vbYes Then Exit Sub
    If Usersettings.PasswordOnWB Then
        If Not ChooseWorkbookPassword(GetMsg("FilePassGroup"), chosen) Then Exit Sub
    Else
        If MsgBox(GetMsg("FilePassRemove"), vbYesNo + vbDefaultButton2, "NADABAS") <> vbYes Then Exit Sub
    End If

    previousNoTest = Usersettings.NoTestAtOpen
    On Error GoTo Failed
    Usersettings.NoTestAtOpen = True
    CurrentDB.LoadWorkbookInfo
    For Each info In CurrentDB.WorkBooks
        fileName = GetFullWorkbookName(AppendBasePath(info.path) & "\" & info.WorkbookName)
        If fileName = "" Or MultipleFiles Then Err.Raise vbObjectError + 680, , "Cannot identify a unique file for " & info.WorkbookName
        For Each opened In Application.Workbooks
            If StrComp(opened.FullName, fileName, vbTextCompare) = 0 Then Err.Raise vbObjectError + 681, , "Close the workbook before changing its password."
        Next opened
        Set changing = Workbooks.Open(Filename:=fileName, UpdateLinks:=0)
        If changing.ReadOnly Then Err.Raise vbObjectError + 682, , "The workbook is read-only."
        changing.Password = chosen
        changing.Save
        If Not changing.Saved Or (changing.HasPassword <> (Len(chosen) > 0)) Then Err.Raise vbObjectError + 683, , "Excel did not save the password change."
        completed = completed + 1
        changing.Close SaveChanges:=False
        Set changing = Nothing
    Next info
    Usersettings.NoTestAtOpen = previousNoTest
    MsgBox GetMsg("M145"), vbInformation, "NADABAS"
    Exit Sub

Failed:
    failure = Err.Description
    Usersettings.NoTestAtOpen = previousNoTest
    On Error Resume Next
    If Not changing Is Nothing Then changing.Close SaveChanges:=False
    MsgBox GetMsg1("FilePassStopped", CStr(completed)) & vbCrLf & fileName & vbCrLf & failure, vbExclamation, "NADABAS"
End Sub
