Option Explicit

Private Const COL_FULL_PATH As Long = 1       ' Fichier
Private Const COL_RELATIVE_PATH As Long = 2   ' Chemin relative
Private Const COL_FILE_NAME As Long = 3       ' Nom de fichier
Private Const MIN_COLUMN_COUNT As Long = 3
Private Const APP_TITLE As String = "Indexation"

'==============================================================
' Example call: uses RepExa (Inputs!B1) and the Fichiers table on "Indexer".
' Replace the two arguments to index any other folder / table.
'==============================================================
Public Sub LancerIndexation()
    Dim n As Long
    n = IndexerRepertoire( _
            ThisWorkbook.Names("RepExa").RefersToRange.Value, _
            ThisWorkbook.Worksheets("Indexer").ListObjects("Fichiers"))
    If n >= 0 Then MsgBox n & " fichier(s) dans l'index.", vbInformation, APP_TITLE
End Sub

'==============================================================
' IndexerRepertoire
' Rep: folder to scan (subfolders included)
' Tbl: table (ListObject) to fill
' Fills ONLY the first 3 columns of Tbl:
'   1 = full path (Fichier)
'   2 = path relative to Rep (Chemin relative)
'   3 = file name (Nom de fichier)
' Columns 4+ are never written. Existing rows whose file is still present
' stay in place (so their other columns remain untouched), rows of files
' that no longer exist are deleted, and new files are appended at the end.
' Returns the number of rows in the table, or -1 on error.
'==============================================================
Public Function IndexerRepertoire(ByVal Rep As String, ByVal Tbl As ListObject) As Long
    Dim fso As Object
    Dim rootFolder As String
    Dim discoveredFiles As Collection
    Dim currentFileSet As Object
    Dim existingFileSet As Object
    Dim existingCount As Long
    Dim newCount As Long
    Dim newRows As Variant
    Dim errNum As Long
    Dim errDesc As String

    IndexerRepertoire = -1

    If Not ValidateTargetTable(Tbl) Then Exit Function

    rootFolder = NormalizeFolderPath(Rep)
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not ValidateRootFolder(fso, rootFolder) Then Exit Function

    SetExcelPerformanceMode True
    On Error GoTo HandleError

    Set discoveredFiles = CollectFiles(fso, rootFolder)
    Set currentFileSet = BuildFileSet(discoveredFiles)

    RemoveMissingFileRows Tbl, currentFileSet

    Set existingFileSet = GetExistingFilePaths(Tbl)
    existingCount = Tbl.ListRows.Count

    newRows = BuildNewFileRows(fso, discoveredFiles, existingFileSet, rootFolder, newCount)
    If newCount > 0 Then
        AppendRowsToTable Tbl, newRows, existingCount, newCount
    End If

    IndexerRepertoire = existingCount + newCount

Cleanup:
    SetExcelPerformanceMode False
    If errNum <> 0 Then
        MsgBox "Erreur " & errNum & ": " & errDesc, vbCritical, APP_TITLE
        IndexerRepertoire = -1
    End If
    Exit Function

HandleError:
    errNum = Err.Number
    errDesc = Err.Description
    Resume Cleanup
End Function

'--------------------------------------------------------------
' Validation & environment helpers
'--------------------------------------------------------------
Private Function ValidateTargetTable(ByVal Tbl As ListObject) As Boolean
    If Tbl Is Nothing Then
        MsgBox "Tableau de destination non défini.", vbExclamation, APP_TITLE
        Exit Function
    End If
    If Tbl.ListColumns.Count < MIN_COLUMN_COUNT Then
        MsgBox "Le tableau doit contenir au moins " & MIN_COLUMN_COUNT & " colonnes.", vbExclamation, APP_TITLE
        Exit Function
    End If
    ValidateTargetTable = True
End Function

Private Function ValidateRootFolder(ByVal Fso As Object, ByVal RootFolder As String) As Boolean
    If Len(RootFolder) = 0 Or Not Fso.FolderExists(RootFolder) Then
        MsgBox "Répertoire introuvable:" & vbCrLf & RootFolder, vbExclamation, APP_TITLE
        Exit Function
    End If
    ValidateRootFolder = True
End Function

Private Function NormalizeFolderPath(ByVal FolderPath As String) As String
    Dim normalized As String
    normalized = Trim$(FolderPath)
    Do While Len(normalized) > 3 And Right$(normalized, 1) = "\"
        normalized = Left$(normalized, Len(normalized) - 1)
    Loop
    NormalizeFolderPath = normalized
End Function

Private Sub SetExcelPerformanceMode(ByVal FastMode As Boolean)
    Application.ScreenUpdating = Not FastMode
    Application.Calculation = IIf(FastMode, xlCalculationManual, xlCalculationAutomatic)
End Sub

'--------------------------------------------------------------
' File discovery helpers
'--------------------------------------------------------------
Private Function CollectFiles(ByVal Fso As Object, ByVal RootFolder As String) As Collection
    Dim files As New Collection
    ScanFolderRecursive Fso.GetFolder(RootFolder), files
    Set CollectFiles = files
End Function

Private Sub ScanFolderRecursive(ByVal Folder As Object, ByVal Files As Collection)
    Dim fileObj As Object
    Dim subFolder As Object

    On Error Resume Next ' skip folders/files without access rights
    For Each fileObj In Folder.Files
        If ShouldIncludeFile(fileObj) Then
            Files.Add fileObj.Path
        End If
    Next fileObj

    For Each subFolder In Folder.SubFolders
        ScanFolderRecursive subFolder, Files
    Next subFolder
    On Error GoTo 0
End Sub

Private Function ShouldIncludeFile(ByVal FileObj As Object) As Boolean
    If Left$(FileObj.Name, 2) = "~$" Then Exit Function
    If StrComp(FileObj.Path, ThisWorkbook.FullName, vbTextCompare) = 0 Then Exit Function
    ShouldIncludeFile = True
End Function

Private Function GetRelativePath(ByVal FullPath As String, ByVal RootFolder As String) As String
    Dim prefix As String
    prefix = RootFolder
    If Right$(prefix, 1) <> "\" Then prefix = prefix & "\"
    GetRelativePath = Mid$(FullPath, Len(prefix) + 1)
End Function

'--------------------------------------------------------------
' Lookup & comparison helpers
'--------------------------------------------------------------
Private Function CreateCaseSensitiveSet() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbBinaryCompare
    Set CreateCaseSensitiveSet = dict
End Function

Private Function BuildFileSet(ByVal Files As Collection) As Object
    Dim fileSet As Object
    Dim i As Long

    Set fileSet = CreateCaseSensitiveSet()
    For i = 1 To Files.Count
        fileSet(CStr(Files(i))) = True
    Next i

    Set BuildFileSet = fileSet
End Function

'--------------------------------------------------------------
' Excel table helpers
'--------------------------------------------------------------
Private Sub RemoveMissingFileRows(ByVal Tbl As ListObject, ByVal CurrentFiles As Object)
    Dim i As Long
    Dim filePath As String

    If Tbl.DataBodyRange Is Nothing Then Exit Sub

    ' Delete bottom-up so row indices remain valid
    For i = Tbl.ListRows.Count To 1 Step -1
        filePath = CStr(Tbl.DataBodyRange.Cells(i, COL_FULL_PATH).Value)
        If Not CurrentFiles.Exists(filePath) Then
            Tbl.ListRows(i).Delete
        End If
    Next i
End Sub

Private Function GetExistingFilePaths(ByVal Tbl As ListObject) As Object
    Dim existingFiles As Object
    Dim columnValues As Variant
    Dim i As Long
    Dim filePath As String

    Set existingFiles = CreateCaseSensitiveSet()
    If Tbl.DataBodyRange Is Nothing Then
        Set GetExistingFilePaths = existingFiles
        Exit Function
    End If

    If Tbl.ListRows.Count = 1 Then
        filePath = CStr(Tbl.DataBodyRange.Cells(1, COL_FULL_PATH).Value)
        If Len(filePath) > 0 Then existingFiles(filePath) = True
    Else
        columnValues = Tbl.ListColumns(COL_FULL_PATH).DataBodyRange.Value
        For i = 1 To UBound(columnValues, 1)
            filePath = CStr(columnValues(i, 1))
            If Len(filePath) > 0 Then existingFiles(filePath) = True
        Next i
    End If

    Set GetExistingFilePaths = existingFiles
End Function

Private Function BuildNewFileRows( _
    ByVal Fso As Object, _
    ByVal Files As Collection, _
    ByVal ExistingFiles As Object, _
    ByVal RootFolder As String, _
    ByRef OutRowCount As Long) As Variant

    Dim buffer() As Variant
    Dim filePath As String
    Dim i As Long

    OutRowCount = 0
    If Files.Count = 0 Then Exit Function

    ReDim buffer(1 To Files.Count, 1 To MIN_COLUMN_COUNT)
    For i = 1 To Files.Count
        filePath = CStr(Files(i))
        If Not ExistingFiles.Exists(filePath) Then
            OutRowCount = OutRowCount + 1
            buffer(OutRowCount, COL_FULL_PATH) = filePath
            buffer(OutRowCount, COL_RELATIVE_PATH) = GetRelativePath(filePath, RootFolder)
            buffer(OutRowCount, COL_FILE_NAME) = Fso.GetFileName(filePath)
        End If
    Next i

    If OutRowCount > 0 Then
        BuildNewFileRows = SliceRows(buffer, OutRowCount)
    End If
End Function

Private Sub AppendRowsToTable( _
    ByVal Tbl As ListObject, _
    ByVal NewRows As Variant, _
    ByVal ExistingCount As Long, _
    ByVal NewRowCount As Long)

    Dim newTotal As Long
    newTotal = ExistingCount + NewRowCount

    If Tbl.ListRows.Count < newTotal Then
        Tbl.Resize Tbl.Range.Resize(newTotal + 1)
    End If

    Tbl.DataBodyRange.Cells(ExistingCount + 1, COL_FULL_PATH) _
        .Resize(NewRowCount, MIN_COLUMN_COUNT).Value = NewRows
End Sub

Private Function SliceRows(ByRef SourceArray() As Variant, ByVal RowCount As Long) As Variant
    Dim result() As Variant
    Dim colCount As Long
    Dim i As Long
    Dim j As Long

    colCount = UBound(SourceArray, 2)
    ReDim result(1 To RowCount, 1 To colCount)

    For i = 1 To RowCount
        For j = 1 To colCount
            result(i, j) = SourceArray(i, j)
        Next j
    Next i

    SliceRows = result
End Function
