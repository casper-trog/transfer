Sub SplitByOrganization()

    ' ---------------------------------------------------------------
    ' CONFIG — adjust these if needed
    ' ---------------------------------------------------------------
    Const DATA_SHEET_NAME   As String = "Sheet1"            ' Sheet tab containing your data
    Const ORG_COLUMN_HEADER As String = "Organization"      ' Exact column header name
    Const BASE_FOLDER       As String = "C:\YourBaseFolder" ' Parent folder containing org subfolders
    ' ---------------------------------------------------------------

    Dim wsSrc       As Worksheet
    Dim wbDst       As Workbook
    Dim wsDst       As Worksheet
    Dim lastRow     As Long
    Dim lastCol     As Long
    Dim orgCol      As Long
    Dim orgValue    As String
    Dim safeOrgName As String
    Dim folderPath  As String
    Dim baseFolder  As String
    Dim orgList     As Object
    Dim i           As Long
    Dim rngData     As Range
    Dim savedCount  As Long
    Dim skipped()   As String
    Dim skipCount   As Long

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    On Error GoTo ErrorHandler

    Set wsSrc = ThisWorkbook.Sheets(DATA_SHEET_NAME)
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, 1).End(xlUp).Row
    lastCol = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column

    ' Find the Organization column
    orgCol = 0
    For i = 1 To lastCol
        If Trim(wsSrc.Cells(1, i).Value) = ORG_COLUMN_HEADER Then
            orgCol = i
            Exit For
        End If
    Next i

    If orgCol = 0 Then
        MsgBox "Column '" & ORG_COLUMN_HEADER & "' not found. Check the header name in the CONFIG section.", vbCritical
        GoTo Cleanup
    End If

    ' Ensure base folder ends with backslash
    baseFolder = BASE_FOLDER
    If Right(baseFolder, 1) <> "\" Then baseFolder = baseFolder & "\"

    ' Collect unique org values (skip blanks)
    Set orgList = CreateObject("Scripting.Dictionary")
    For i = 2 To lastRow
        orgValue = Trim(wsSrc.Cells(i, orgCol).Value)
        If orgValue <> "" And Not orgList.Exists(orgValue) Then
            orgList.Add orgValue, orgValue
        End If
    Next i

    If orgList.Count = 0 Then
        MsgBox "No data rows found.", vbExclamation
        GoTo Cleanup
    End If

    Set rngData = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, lastCol))

    savedCount = 0
    skipCount = 0
    ReDim skipped(0)

    Dim orgKey As Variant
    For Each orgKey In orgList.Keys

        orgValue = CStr(orgKey)

        ' Sanitize org name for use in file name (Windows disallows: \ / : * ? " < > |)
        safeOrgName = orgValue
        Dim invalidChars As Variant
        Dim ch As Variant
        invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        For Each ch In invalidChars
            safeOrgName = Replace(safeOrgName, ch, "_")
        Next ch

        folderPath = baseFolder & safeOrgName & "\"

        ' Skip if the folder does not exist — never create it
        If Dir(folderPath, vbDirectory) = "" Then
            skipCount = skipCount + 1
            ReDim Preserve skipped(skipCount - 1)
            skipped(skipCount - 1) = orgValue
        Else
            ' Filter source data to this org only
            rngData.AutoFilter Field:=orgCol, Criteria1:=orgValue

            ' Create a new workbook with a single sheet
            Set wbDst = Workbooks.Add
            Do While wbDst.Sheets.Count > 1
                wbDst.Sheets(wbDst.Sheets.Count).Delete
            Loop
            Set wsDst = wbDst.Sheets(1)
            wsDst.Name = DATA_SHEET_NAME

            ' Copy all visible rows (header + filtered data) in one operation
            rngData.SpecialCells(xlCellTypeVisible).Copy
            wsDst.Range("A1").PasteSpecial xlPasteAll
            Application.CutCopyMode = False

            wsDst.Columns.AutoFit

            wbDst.SaveAs Filename:=folderPath & "Failure overview - " & safeOrgName & ".xlsx", _
                         FileFormat:=xlOpenXMLWorkbook, _
                         CreateBackup:=False
            wbDst.Close SaveChanges:=False

            savedCount = savedCount + 1
        End If

        ' Always clear the AutoFilter before the next iteration
        If wsSrc.AutoFilterMode Then wsSrc.AutoFilterMode = False

    Next orgKey

    ' Final summary
    Dim msg As String
    msg = "Done! Files saved for " & savedCount & " organisation(s)."
    If skipCount > 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              skipCount & " organisation(s) skipped (no matching folder found):" & vbCrLf
        For i = 0 To skipCount - 1
            msg = msg & "  - " & skipped(i) & vbCrLf
        Next i
    End If
    MsgBox msg, vbInformation

    GoTo Cleanup

ErrorHandler:
    MsgBox "Error on organisation '" & orgValue & "':" & vbCrLf & Err.Description, vbCritical
    ' Close any half-written workbook
    If Not wbDst Is Nothing Then
        On Error Resume Next
        If wbDst.Name <> ThisWorkbook.Name Then wbDst.Close SaveChanges:=False
        On Error GoTo 0
    End If
    ' Always restore the source sheet's AutoFilter
    If wsSrc.AutoFilterMode Then wsSrc.AutoFilterMode = False

Cleanup:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.CutCopyMode = False

End Sub
