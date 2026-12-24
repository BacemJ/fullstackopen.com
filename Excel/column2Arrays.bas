Function column2Array(sheetName As String, tableName As String, columnName As String) As Variant
    Dim r2 As Variant
    Dim i As Long
    Dim r() As Variant
    r2 = ThisWorkbook.Sheets(sheetName).ListObjects(tableName).ListColumns(columnName).DataBodyRange.Value
    ReDim r(1 To UBound(r2))
    For i = 1 To UBound(r2)
        r(i) = r2(i, 1)
    Next i
    column2Array = r
End Function
Function GetLastNumber(txt As String) As Long
    Dim regex As Object, matches As Object
    Set regex = CreateObject("VBScript.RegExp")
    With regex
        .Pattern = "(\d+)$"
        .Global = False
    End With
    
    If regex.Test(txt) Then
        Set matches = regex.Execute(txt)
        GetLastNumber = CLng(matches(0).SubMatches(0))
    Else
        GetLastNumber = 0   ' or handle error
    End If
End Function
Function OneDArrayToColumn(arr As Variant) As Variant
    Dim i As Long
    ' Convert to 2D (vertical)
    Dim arr2D() As Variant
    ReDim arr2D(1 To UBound(arr), 1 To 1)
    
    For i = 1 To UBound(arr)
        arr2D(i, 1) = arr(i)
    Next i
    OneDArrayToColumn = arr2D
End Function
Sub ResizeTableRows(tbl As ListObject, nRows As Long)
    tbl.Resize tbl.Range.Worksheet.Range(tbl.Range.Cells(1, 1), _
                                         tbl.Range.Cells(1 + nRows, tbl.Range.columns.count))
End Sub
Function GetIntersectionValue(tblRange As Range, colHeader As Variant, rowHeader As Variant) As Variant
    Dim colIndex As Long
    Dim rowIndex As Long
    Dim firstRow() As Variant
    Dim firstCol() As Variant
    Dim error As String
    error = ""
    ' First row (excluding top-left cell)
    firstRow = range2Array(tblRange.Rows(1).Offset(0, 1).Resize(1, tblRange.columns.count - 1))
    ' First column (excluding top-left cell)
    firstCol = range2Array(tblRange.columns(1).Offset(1, 0).Resize(tblRange.Rows.count - 1, 1))
    
    ' Find column index
    On Error Resume Next
    colIndex = findInArray(firstRow, colHeader, 1) + 1
    rowIndex = findInArray(firstCol, rowHeader, 1) + 1
    On Error GoTo 0
    ' errorr message
    If colIndex = -1 Then
        error = colHeader & " was not found"
    End If
    If rowIndex = -1 Then
        error = error & " " & rowHeader & " was not found"
    End If
    If error = "" Then
        GetIntersectionValue = tblRange.Cells(rowIndex, colIndex).Value
        Exit Function
    End If
    
    ' Return intersection value
    GetIntersectionValue = error
End Function
Function ConcatRange(rng As Range, Optional delimiter As String = ",") As String
    Dim cell As Range
    Dim result As String
    
    result = ""
    
    For Each cell In rng
        If Len(Trim(cell.Value)) > 0 Then
            If result = "" Then
                result = cell.Value
            Else
                result = result & delimiter & cell.Value
            End If
        End If
    Next cell
    
    ConcatRange = result
End Function
Function ConcatRangeUnique(rng As Range, Optional delimiter As String = ",") As String
    Dim cell As Range
    Dim result As String
    Dim dict As Object
    
    ' Use a dictionary to track unique values
    Set dict = CreateObject("Scripting.Dictionary")
    
    result = ""
    
    For Each cell In rng
        If Len(Trim(cell.Value)) > 0 Then
            If Not dict.Exists(CStr(cell.Value)) Then
                dict.Add CStr(cell.Value), True
                If result = "" Then
                    result = cell.Value
                Else
                    result = result & delimiter & cell.Value
                End If
            End If
        End If
    Next cell
    
    ConcatRangeUnique = result
End Function
' VBA code to check if a worksheet exists
Function SheetExists(sheetName As String, Optional wb As Workbook) As Boolean
    ' If no workbook is specified, default to the active workbook
    If wb Is Nothing Then Set wb = ThisWorkbook
    
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Sheets(sheetName)
    On Error GoTo 0
    
    ' If ws is nothing, the sheet does not exist
    SheetExists = Not ws Is Nothing
End Function

Function findInArray(a() As Variant, look As Variant, startFrom As Long) As Long
    Dim i As Long
    Dim F As String
    F = look & ""
    For i = startFrom To UBound(a)
        If a(i) & "" = F Then
            findInArray = i
            Exit Function
        End If
    Next i
    findInArray = -1
End Function


Function range2Array(r As Range) As Variant
 Dim i As Long
 Dim j As Long
 Dim a As Variant
 Dim t() As Variant
 Dim n As Long
 n = 1
 a = r.Value
 ReDim t(1 To UBound(a, 2) * UBound(a, 1))
 'Debug.Print LBound(a, 1)
 'Debug.Print UBound(a, 1)
 For i = LBound(a, 1) To UBound(a, 1)
    For j = LBound(a, 2) To UBound(a, 2)
        t(n) = a(i, j)
        n = n + 1
    Next j
 Next i
 range2Array = t
End Function

Sub DeleteArrayElement(arr() As Variant, ByVal index As Long)
    Dim i As Long
    For i = index To UBound(arr) - 1
        arr(i) = arr(i + 1)
    Next i
    ReDim Preserve arr(LBound(arr) To UBound(arr) - 1)
End Sub
Function ConcatArrays(a As Variant, b As Variant) As Variant
    Dim result() As Variant
    Dim i As Long, n As Long

    n = UBound(a) + UBound(b) - LBound(b) + 1
    ReDim result(LBound(a) To n)

    'Copy A
    For i = LBound(a) To UBound(a)
        result(i) = a(i)
    Next i

    'Copy B
    For i = LBound(b) To UBound(b)
        result(i - LBound(b) + 1 + UBound(a)) = b(i)
    Next i

    ConcatArrays = result
End Function

Sub ShrinkTableRows(tbl As ListObject, keepRows As Long)
    Dim lastRow As Long
    Dim extra As Long
    lastRow = tbl.DataBodyRange.Rows.count
    extra = lastRow - keepRows

    If extra > 0 Then
        tbl.DataBodyRange.Rows(lastRow - extra + 1 & ":" & lastRow).Delete
    End If
End Sub
Sub ResizeTable(tbl As ListObject, newRowCount As Long)
    Dim newRange As Range
    Set newRange = tbl.Range.Resize(newRowCount + 1) ' +1 for header row
    tbl.Resize newRange
End Sub
Sub newTableSize(tbl As ListObject, newRowCount As Long)
    ShrinkTableRows tbl, newRowCount
    ResizeTable tbl, newRowCount
End Sub
Function filterColumnsArray(allColumns As Variant, keepColumns As Variant) As Variant
    Dim temp() As String
    Dim count As Long
    Dim i As Long

    ReDim temp(0 To 0)
    count = -1

    For i = LBound(allColumns) To UBound(allColumns)
        If keepColumns(i) = 1 Then
            count = count + 1
            ReDim Preserve temp(0 To count)
            temp(count) = allColumns(i)
        End If
    Next i

    filterColumnsArray = temp
End Function


