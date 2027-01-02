Attribute VB_Name = "xAntalLinier"
Option Private Module
Option Explicit



Private Sub AntalKodeliner()

Dim n As Long
Dim awb As Workbook
Dim VBC As VBComponent
        n = 0
        Set awb = ActiveWorkbook
        For Each VBC In awb.VBProject.VBComponents
            n = n + VBC.CodeModule.CountOfLines
        Next VBC
        MsgBox n, vbCritical
End Sub

Public Sub ExportVisualBasicCode()
    Const PADDING As Long = 24



    Dim VBComponent As Object
    Dim count As Integer
    Dim path As String
    Dim directory As String
    Dim extension As String

    directory = ActiveWorkbook.path & "\VisualBasic"
    count = 0

    InterfaceFileScripting.CreateFolder directory


    For Each VBComponent In ActiveWorkbook.VBProject.VBComponents
        Select Case VBComponent.Type
            Case vbext_ct_ClassModule, vbext_ct_Document
                extension = ".cls"
            Case vbext_ct_MSForm
                extension = ".frm"
            Case vbext_ct_StdModule
                extension = ".bas"
            Case Else
                extension = ".txt"
        End Select

        On Error Resume Next
        err.Clear

        path = directory & "\" & VBComponent.name & extension

        Call VBComponent.export(path)
        If err.Number <> 0 Then
            MsgBox "Failed to export " & VBComponent.name & " to " & path, vbCritical
        Else
            count = count + 1
            Debug.Print "Exported " & Left$(VBComponent.name & ":" & Space$(PADDING), PADDING) & path
        End If


        On Error GoTo 0

    Next


End Sub

Public Sub SaveActiveWorkbook()
Dim awb As Workbook
    Set awb = GetAwb()
    StartBetterTimer
    awb.Save
    MsgBox "Time: " & GetTimeUsed
End Sub


Public Sub ExtractText()
    Dim VBComponent As Object
        Dim count As Integer
        Dim control As Object
        Dim v As Variant
        Dim cap As String
        Dim w As Variant
        Dim tag As Integer
        Dim WS As Worksheet


    Set WS = Worksheets("NewForms")
    For Each VBComponent In ActiveWorkbook.VBProject.VBComponents
        If VBComponent.Type = vbext_ct_MSForm Then
            cap = ""
            'On Error Resume Next
            VBComponent.Activate

            cap = VBComponent.Properties("Caption")
            If Len(cap) <> 0 Then
                    count = count + 1
                    WS.Cells(count, 1) = VBComponent.name
                    WS.Cells(count, 2) = "CAPTION"
                    WS.Cells(count, 3) = cap
              End If

              For Each control In VBComponent.Designer.Controls
                 On Error Resume Next
                 tag = 0
                 tag = control.tag
                 cap = ""
                 cap = control.Caption

             '    v = TypeName(control)
               '  If v = "Label" Or v = "Commandbutton" Then
                If Len(cap) <> 0 And tag <> 99 Then
                    count = count + 1
                    WS.Cells(count, 1) = VBComponent.name
                    WS.Cells(count, 2) = control.name
                    WS.Cells(count, 3) = control.Caption
                 End If
              Next control
        End If
        Next VBComponent
        MsgBox (count)
End Sub
