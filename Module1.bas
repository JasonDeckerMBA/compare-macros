Attribute VB_Name = "Module1"
Option Explicit

' ===== helpers =====
Private Function GetVBProject(ByVal wb As Workbook) As Object
    On Error Resume Next
    Set GetVBProject = wb.VBProject
    On Error GoTo 0
End Function

Private Function ReadModuleText(ByVal comp As Object) As String
    On Error Resume Next
    Dim cm As Object
    Set cm = comp.CodeModule
    If Not cm Is Nothing Then
        ReadModuleText = cm.Lines(1, cm.CountOfLines)
    Else
        ReadModuleText = ""
    End If
    On Error GoTo 0
End Function

Private Function NormalizeText(ByVal s As String) As String
    Dim arr() As String, i As Long
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    arr = Split(s, vbLf)
    For i = LBound(arr) To UBound(arr)
        arr(i) = RTrim$(arr(i))
        If Len(arr(i)) = 0 Then arr(i) = ""
    Next
    NormalizeText = Join(arr, vbLf)
End Function

Private Sub WriteDiffRow(ws As Worksheet, ByRef r As Long, ByVal modName As String, _
                         ByVal kind As String, ByVal jNo As Variant, ByVal aNo As Variant, _
                         ByVal jTxt As String, ByVal aTxt As String)
    ws.Cells(r, 1).Value = modName
    ws.Cells(r, 2).Value = kind
    ws.Cells(r, 3).Value = IIf(jNo = 0, "", jNo)
    ws.Cells(r, 4).Value = IIf(aNo = 0, "", aNo)
    ws.Cells(r, 5).Value = jTxt
    ws.Cells(r, 6).Value = aTxt
    Select Case kind
        Case "Add":    ws.Rows(r).Interior.Color = RGB(223, 240, 216)
        Case "Remove": ws.Rows(r).Interior.Color = RGB(242, 222, 222)
        Case "Change": ws.Rows(r).Interior.Color = RGB(252, 248, 227)
    End Select
    r = r + 1
End Sub

Private Sub DiffToSheet(ByVal modName As String, ByVal julyText As String, ByVal augText As String, _
                        ByVal ws As Worksheet, ByRef nextRow As Long)
    Dim jArr() As String, aArr() As String
    Dim i As Long, maxI As Long
    jArr = Split(julyText, vbLf)
    aArr = Split(augText, vbLf)
    maxI = UBound(jArr)
    If UBound(aArr) > maxI Then maxI = UBound(aArr)

    For i = 0 To maxI
        Dim jNo As Long, aNo As Long, jTxt As String, aTxt As String, kind As String
        jNo = IIf(i <= UBound(jArr), i + 1, 0)
        aNo = IIf(i <= UBound(aArr), i + 1, 0)
        jTxt = IIf(jNo > 0, jArr(i), "")
        aTxt = IIf(aNo > 0, aArr(i), "")
        If jTxt = "" And aTxt <> "" Then
            kind = "Add"
        ElseIf jTxt <> "" And aTxt = "" Then
            kind = "Remove"
        ElseIf jTxt = aTxt Then
            kind = "Same"
        Else
            kind = "Change"
        End If
        If kind <> "Same" Then
            WriteDiffRow ws, nextRow, modName, kind, jNo, aNo, jTxt, aTxt
        End If
    Next i
End Sub

Public Sub CompareVBACodeBetweenWorkbooks()
    ' ... (all the existing helper functions from earlier stay the same)
    ' (GetVBProject, ReadModuleText, NormalizeText, WriteDiffRow, DiffToSheet)

    Dim julyPath As String, augPath As String
    Dim wbJuly As Workbook, wbAug As Workbook
    Dim projJuly As Object, projAug As Object
    Dim dictJuly As Object, dictAug As Object
    Dim comp As Object, name As String, code As String

    julyPath = Application.GetOpenFilename("Excel Macro Files (*.xlsm), *.xlsm", , "Select JULY workbook")
    If julyPath = "False" Then Exit Sub
    augPath = Application.GetOpenFilename("Excel Macro Files (*.xlsm), *.xlsm", , "Select AUGUST workbook")
    If augPath = "False" Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbJuly = Workbooks.Open(julyPath, ReadOnly:=True)
    Set wbAug = Workbooks.Open(augPath, ReadOnly:=True)

    Set projJuly = GetVBProject(wbJuly)
    Set projAug = GetVBProject(wbAug)
    If projJuly Is Nothing Or projAug Is Nothing Then
        MsgBox "Cannot access VBProject(s). Enable 'Trust access to the VBA project object model'.", vbCritical
        GoTo Cleanup
    End If

    Set dictJuly = CreateObject("Scripting.Dictionary")
    Set dictAug = CreateObject("Scripting.Dictionary")

    For Each comp In projJuly.VBComponents
        dictJuly(comp.name) = NormalizeText(ReadModuleText(comp))
    Next
    For Each comp In projAug.VBComponents
        dictAug(comp.name) = NormalizeText(ReadModuleText(comp))
    Next

    ' === NEW workbook for results (visible) ===
    Dim wbOut As Workbook
    Set wbOut = Application.Workbooks.Add
    wbOut.Windows(1).Visible = True
    wbOut.Title = "VBA Compare Results"

    Dim wsSummary As Worksheet, wsDetail As Worksheet
    Set wsSummary = wbOut.Worksheets(1): wsSummary.name = "VBA Compare - Summary"
    Set wsDetail = wbOut.Worksheets.Add(After:=wsSummary): wsDetail.name = "VBA Compare - Detail"

    wsSummary.Range("A1:D1").Value = Array("Module", "Status", "July Lines", "August Lines")
    wsSummary.Rows(1).Font.Bold = True
    wsDetail.Range("A1:F1").Value = Array("Module", "Kind", "July Line #", "August Line #", "July Text", "August Text")
    wsDetail.Rows(1).Font.Bold = True
    wsDetail.Columns("A:F").ColumnWidth = 35
    wsDetail.Columns("C:D").ColumnWidth = 12

    Dim allNames As Object: Set allNames = CreateObject("Scripting.Dictionary")
    Dim k As Variant
    For Each k In dictJuly.Keys: allNames(k) = 1: Next
    For Each k In dictAug.Keys: allNames(k) = 1: Next

    Dim sr As Long: sr = 2
    Dim dr As Long: dr = 2

    For Each k In allNames.Keys
        Dim jHas As Boolean, aHas As Boolean, jCode As String, aCode As String, status As String
        jHas = dictJuly.Exists(k): aHas = dictAug.Exists(k)
        jCode = IIf(jHas, dictJuly(k), "")
        aCode = IIf(aHas, dictAug(k), "")

        If jHas And Not aHas Then
            status = "Removed in August"
        ElseIf Not jHas And aHas Then
            status = "Added in August"
        ElseIf jCode = aCode Then
            status = "Identical"
        Else
            status = "Changed"
        End If

        wsSummary.Cells(sr, 1).Value = CStr(k)
        wsSummary.Cells(sr, 2).Value = status
        wsSummary.Cells(sr, 3).Value = IIf(jHas, UBound(Split(jCode, vbLf)) + 1, 0)
        wsSummary.Cells(sr, 4).Value = IIf(aHas, UBound(Split(aCode, vbLf)) + 1, 0)
        sr = sr + 1

        If status = "Changed" Then
            DiffToSheet CStr(k), jCode, aCode, wsDetail, dr
        End If
    Next

    wsSummary.Columns.AutoFit
    wsDetail.Rows(1).Interior.Color = RGB(230, 230, 230)
    wsDetail.Columns.AutoFit

    ' Try to save to a writable path (but don’t error if blocked)
    Dim savedPath As String
    savedPath = TrySaveResults(wbOut)
    If Len(savedPath) > 0 Then
        MsgBox "VBA comparison complete." & vbCrLf & "Saved: " & savedPath, vbInformation
    Else
        MsgBox "VBA comparison complete." & vbCrLf & _
               "Results are open in a NEW workbook titled 'VBA Compare Results'." & vbCrLf & _
               "Use File ? Save As to store it anywhere you like.", vbInformation
    End If

Cleanup:
    On Error Resume Next
    If Not wbJuly Is Nothing Then wbJuly.Close SaveChanges:=False
    If Not wbAug Is Nothing Then wbAug.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

Private Function TrySaveResults(ByVal wbOut As Workbook) As String
    On Error Resume Next
    Dim fn As String, ts As String
    ts = Format(Now, "yyyymmdd_HHMMSS")
    fn = "VBA_Compare_Results_" & ts & ".xlsx"

    Dim candidates As Variant, p As Variant, full As String
    candidates = Array( _
        Environ$("USERPROFILE") & "\Desktop\", _
        Environ$("OneDrive") & "\Desktop\", _
        Environ$("USERPROFILE") & "\Documents\", _
        Environ$("TEMP") & "\")

    Dim i As Long
    For Each p In candidates
        If Len(Dir(p, vbDirectory)) > 0 Then
            full = p & fn
            Err.Clear
            Application.DisplayAlerts = False
            wbOut.SaveAs Filename:=full, FileFormat:=xlOpenXMLWorkbook
            Application.DisplayAlerts = True
            If Err.Number = 0 Then
                TrySaveResults = full
                Exit Function
            End If
        End If
    Next p
    TrySaveResults = ""
End Function



