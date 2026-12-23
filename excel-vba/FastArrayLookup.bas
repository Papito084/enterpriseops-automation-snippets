Attribute VB_Name = "FastArrayLookup"
Option Explicit

' =============================================================================
' FastArrayLookup
' Performs an O(1) in-memory lookup between two Excel ranges using a
' Scripting.Dictionary and Variant arrays instead of cell-by-cell VLOOKUP.
'
' Guide: https://excel.enterpriseops.dev/posts/accelerate-vba-loop-large-dataset-enterprise-excel/
' =============================================================================

Public Sub MapLookupValues( _
    ByVal lookupRange As Range, _
    ByVal keyColIndex As Long, _
    ByVal valColIndex As Long, _
    ByVal targetKeyRange As Range, _
    ByVal outputStartCell As Range)

    Dim prevCalc As XlCalculation
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean

    prevCalc = Application.Calculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo Cleanup

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim srcArr As Variant
    Dim tgtArr As Variant
    srcArr = lookupRange.Value2
    tgtArr = targetKeyRange.Value2

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim i As Long
    Dim key As String

    For i = 1 To UBound(srcArr, 1)
        key = Trim$(CStr(srcArr(i, keyColIndex)))
        If Len(key) > 0 Then
            If Not dict.Exists(key) Then
                dict.Add key, srcArr(i, valColIndex)
            End If
        End If
    Next i

    Dim rowCount As Long
    rowCount = UBound(tgtArr, 1)

    Dim outArr() As Variant
    ReDim outArr(1 To rowCount, 1 To 1)

    For i = 1 To rowCount
        key = Trim$(CStr(tgtArr(i, 1)))
        If dict.Exists(key) Then
            outArr(i, 1) = dict(key)
        Else
            outArr(i, 1) = CVErr(xlErrNA)
        End If
    Next i

    outputStartCell.Resize(rowCount, 1).Value2 = outArr

Cleanup:
    Set dict = Nothing
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen

    If Err.Number <> 0 Then
        Err.Raise Err.Number, "FastArrayLookup.MapLookupValues", Err.Description
    End If
End Sub
