Attribute VB_Name = "modBatchClaims"
' ===========================================================================
' modBatchClaims – All-in-one: Claim form generation, summary, PDF merge
' WITH PYTHON CHECKBOX INTEGRATION (FIXED VERSION)
' ===========================================================================

Option Explicit

Const OUT_FOLDER  As String = "C:\WDRSL_ClaimForm_Generator\Completed_PDFs\"
Const MAP_FOLDER  As String = "\Images\Maps\"
Const QR_FOLDER   As String = "C:\WDRSL_ClaimForm_Generator\Images\QRcode\"
Const LOGO_PATH   As String = "C:\WDRSL_ClaimForm_Generator\Images\LOGO\RSL_Logo.png"

'============================================================================
' Entry point – assign your "Run Claim Forms" button to this
'============================================================================
Public Sub ProcessAllSelectedClaims()
    Dim wb            As Workbook:  Set wb = ThisWorkbook
    Dim wsDash        As Worksheet: Set wsDash = wb.Sheets("Dashboard")
    Dim selectedTowns As Collection: Set selectedTowns = New Collection
    Dim pdfFiles      As Collection: Set pdfFiles = New Collection

    Dim destShort    As String
    Dim meetingDate  As String
    Dim r            As Long

    ' 1) Host (dest) town goes OFF & grayed out
    destShort = Trim(wsDash.Range("D8").Value)
    For r = 10 To 46
        If StrComp(Trim(wsDash.Cells(r, "W").Value), destShort, vbTextCompare) = 0 Then
            wsDash.Cells(r, "X").Value = False
            On Error Resume Next
              With wsDash.Shapes("btn_" & Replace(destShort, " ", "_"))
                .Fill.ForeColor.RGB = RGB(200, 200, 200)
                .Line.ForeColor.RGB = RGB(150, 150, 150)
              End With
            On Error GoTo 0
            Exit For
        End If
    Next r

    ' 2) Collect all other selected origins
    For r = 10 To 46
        If wsDash.Cells(r, "X").Value = True Then
            selectedTowns.Add Trim(wsDash.Cells(r, "W").Value)
        End If
    Next r

    If selectedTowns.Count = 0 Then
        MsgBox "Please select at least one origin (X10:X46).", vbExclamation
        Exit Sub
    End If

    ' 3) Build timestamped output folder
    Dim tsFolder As String
    tsFolder = OUT_FOLDER & Format(Now, "yyyy-mm-dd_HHmm") & "\"
    If Dir(tsFolder, vbDirectory) = "" Then MkDir tsFolder

    ' 4) Generate one PDF per town & build summary
    Dim town    As Variant, pdfPath As String
    Dim km As Double, rtKms As Double, claimVal As Double, routeURL As String, originAddr As String
    Dim summaryRows() As Variant, idx As Long
    meetingDate = wsDash.Range("D7").Value
    ReDim summaryRows(1 To selectedTowns.Count, 1 To 5)
    idx = 0

    Application.ScreenUpdating = False

    For Each town In selectedTowns
        idx = idx + 1
        pdfPath = tsFolder _
                & Replace(town, " ", "_") _
                & "_to_" & Replace(destShort, " ", "_") _
                & "_" & Format(CDate(meetingDate), "yyyy-mm-dd") & ".pdf"

        ' --- Build summary fields ---
        originAddr = GetOriginAddress(CStr(town), wb)
        km = GetMatrixKM(CStr(town), destShort, wb)
        If km = -1 Then km = 0
        rtKms = km * 2
        claimVal = Round(rtKms * wsDash.Range("D6").Value, 2)
        routeURL = BuildRouteURL(originAddr, GetDestAddress(destShort, wb))

        summaryRows(idx, 1) = town
        summaryRows(idx, 2) = originAddr
        summaryRows(idx, 3) = rtKms
        summaryRows(idx, 4) = claimVal
        summaryRows(idx, 5) = routeURL

        If GenerateSingleClaim(CStr(town), destShort, CStr(meetingDate), pdfPath) Then
            pdfFiles.Add pdfPath
        End If
    Next town

    Application.ScreenUpdating = True

    ' === Generate summary PDF as the first page ===
    Dim summaryPDFPath As String
    summaryPDFPath = tsFolder & "Summary_Report.pdf"
    If idx > 0 Then
        GenerateSummaryReport summaryRows, idx, tsFolder

        ' === ADD CHECKBOXES TO SUMMARY PDF USING PYTHON OCR ===
        On Error Resume Next
        Call AddCheckboxesToSummaryPDF(summaryPDFPath, idx)
        If Err.Number <> 0 Then
            MsgBox "Warning: Could not add checkboxes to summary PDF." & vbCrLf & _
                   "Error: " & Err.Description & vbCrLf & vbCrLf & _
                   "The PDF was still created successfully without interactive checkboxes.", vbExclamation
            Err.Clear
        End If
        On Error GoTo 0
    End If

    ' === Build new collection: summary first, then claims ===
    Dim allPDFs As New Collection
    If Dir(summaryPDFPath) <> "" Then
        allPDFs.Add summaryPDFPath ' add summary
    End If
    Dim p As Variant
    For Each p In pdfFiles
        allPDFs.Add p
    Next p

    ' === If >1 PDF, combine into single file (with summary as page 1) ===
    If allPDFs.Count > 1 Then
        Dim finalPDF As String
        finalPDF = tsFolder _
                 & "Combined_Claims_" & Replace(destShort, " ", "_") _
                 & "_" & Format(CDate(meetingDate), "yyyy-mm-dd") & ".pdf"
        If CombinePDFs(allPDFs, finalPDF) Then
            MsgBox "✓ Combined PDF created:" & vbCrLf & finalPDF, vbInformation
            Shell "explorer.exe /select,""" & finalPDF & """", vbNormalFocus
        End If
    ElseIf allPDFs.Count = 1 Then
        MsgBox "✓ Claim PDF saved to:" & vbCrLf & allPDFs(1), vbInformation
        Shell "explorer.exe /select,""" & allPDFs(1) & """", vbNormalFocus
    End If

    ' 7) Return to Dashboard
    wb.Sheets("Dashboard").Activate
End Sub

'============================================================================
' GenerateSingleClaim – makes one PDF from Template for a given origin/dest
'============================================================================
Public Function GenerateSingleClaim( _
    originShort As String, _
    destShort As String, _
    meetingDate As String, _
    pdfPath As String _
) As Boolean

    On Error GoTo CleanFail
    GenerateSingleClaim = False

    Dim wb           As Workbook:  Set wb = ThisWorkbook
    Dim wsTemp       As Worksheet
    Dim wsAddr       As Worksheet: Set wsAddr = wb.Sheets("RSL-WD-Sub-Branch_Address_Book")
    Dim wsMatrix     As Worksheet: Set wsMatrix = wb.Sheets("RSL_Distance_Matrix")
    Dim i As Long, j As Long, found As Boolean

    ' — copy Template to new sheet —
    Application.ScreenUpdating = False
    wb.Sheets("Template").Copy After:=wb.Sheets(wb.Sheets.Count)
    Set wsTemp = ActiveSheet
    Application.ScreenUpdating = True

    ' — lookup origin & dest fullname + address —
    Dim originFull As String, originAddr As String
    found = False
    For i = 2 To wsAddr.Cells(wsAddr.Rows.Count, "A").End(xlUp).row
        If StrComp(wsAddr.Cells(i, "A").Value, originShort, vbTextCompare) = 0 Then
            originFull = wsAddr.Cells(i, "C").Value
            originAddr = wsAddr.Cells(i, "D").Value
            found = True: Exit For
        End If
    Next i
    If Not found Then Err.Raise vbObjectError, , "Origin not in Address Book: " & originShort

    Dim destFull As String, destAddr As String
    found = False
    For i = 2 To wsAddr.Cells(wsAddr.Rows.Count, "A").End(xlUp).row
        If StrComp(wsAddr.Cells(i, "A").Value, destShort, vbTextCompare) = 0 Then
            destFull = wsAddr.Cells(i, "C").Value
            destAddr = wsAddr.Cells(i, "D").Value
            found = True: Exit For
        End If
    Next i
    If Not found Then Err.Raise vbObjectError, , "Dest not in Address Book: " & destShort

    ' === Fill all NEW cell paths (updated for 2025 template) ===
    Dim km As Double, rate As Double, rtKms As Double, claimVal As Double

    ' — lookup distance in matrix —
    found = False
    For i = 2 To wsMatrix.Cells(wsMatrix.Rows.Count, "A").End(xlUp).row
        If StrComp(wsMatrix.Cells(i, "A").Value, originShort, vbTextCompare) = 0 Then
            For j = 2 To wsMatrix.Cells(1, Columns.Count).End(xlToLeft).Column
                If StrComp(wsMatrix.Cells(1, j).Value, destShort, vbTextCompare) = 0 Then
                    If IsNumeric(wsMatrix.Cells(i, j).Value) Then
                        km = wsMatrix.Cells(i, j).Value: found = True
                    End If
                    Exit For
                End If
            Next j
            Exit For
        End If
    Next i
    If Not found Then Err.Raise vbObjectError, , "Distance not found for " & originShort & "→" & destShort

    rate = ThisWorkbook.Sheets("Dashboard").Range("D6").Value
    rtKms = km * 2
    claimVal = Round(rtKms * rate, 2)

With wsTemp
    ' Subbranch data (origin)
    On Error Resume Next
    .Range("D12").Value = originFull
    .Range("D13").Value = originAddr
    If Err.Number <> 0 Then
        MsgBox "⚠ Write failed. D12 or D13 might be locked or unmerged.", vbCritical
        Err.Clear
    End If
    On Error GoTo 0

    ' Additional legacy fields (optional)
    .Range("C7").Value = originFull                    ' Possibly used elsewhere
    .Range("D13").Font.Bold = False                    ' Optional formatting

    ' Distance/claim info - CORRECTED CELL REFERENCES (J27-J30)
    .Range("J27").Value = km
    .Range("J27").NumberFormat = "0"" km"""
    .Range("J28").Value = rtKms
    .Range("J28").NumberFormat = "0"" km"""
    .Range("J29").Value = rate
    .Range("J30").Value = claimVal
    .Range("J30").NumberFormat = "$#,##0.00"
End With

    ' === Build paths and URL for this claim - CORRECTED TO REPLACE SPACES ===
    Dim mapFile As String, mapPath As String
    mapFile = Replace(originShort, " ", "_") & "_to_" & Replace(destShort, " ", "_") & ".png"
    mapPath = wb.Path & MAP_FOLDER & mapFile

    Dim qrFile As String, qrPath As String
    qrFile = Replace(originShort, " ", "_") & "_to_" & Replace(destShort, " ", "_") & ".png"
    qrPath = QR_FOLDER & qrFile

    Dim routeURL As String
    routeURL = "https://www.google.com/maps/dir/" & Replace(originAddr, " ", "+") & "/" & Replace(destAddr, " ", "+")

    ' === Insert images and hyperlink ===
    On Error Resume Next
    InsertClaimFormImagesAndLink wsTemp, mapPath, qrPath, routeURL
    If Err.Number <> 0 Then
        MsgBox "Warning: Could not insert images for " & originShort & ": " & Err.Description, vbExclamation
        Err.Clear
    End If
    On Error GoTo CleanFail

    ' === Insert RSL Logo ===
    On Error Resume Next
    InsertRSLLogo wsTemp
    If Err.Number <> 0 Then
        MsgBox "Warning: Could not insert RSL logo: " & Err.Description, vbExclamation
        Err.Clear
    End If
    On Error GoTo CleanFail

    ' === Set Page Setup for proper margins ===
    With wsTemp.PageSetup
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.25)
        .BottomMargin = Application.InchesToPoints(0.25)
        .HeaderMargin = Application.InchesToPoints(0)
        .FooterMargin = Application.InchesToPoints(0)
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With

    ' — export to PDF —
    wsTemp.ExportAsFixedFormat _
      Type:=xlTypePDF, _
      Filename:=pdfPath, _
      Quality:=xlQualityStandard, _
      IncludeDocProperties:=True, _
      IgnorePrintAreas:=False

    GenerateSingleClaim = True
    GoTo CleanExit

CleanFail:
    MsgBox "Error generating claim for " & originShort & ": " & Err.Description, vbCritical
    GenerateSingleClaim = False

CleanExit:
    ' — delete the temp sheet —
    Application.DisplayAlerts = False
    If Not wsTemp Is Nothing Then
        wsTemp.Delete
    End If
    Application.DisplayAlerts = True
End Function

'============================================================================
' GenerateSummaryReport – creates summary PDF using Claim_Report template
' FIXED: Now properly allows all rows to display (not just first 15)
'============================================================================
Sub GenerateSummaryReport(summaryRows As Variant, summaryCount As Long, outFolder As String)
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim ws As Worksheet

    ' Check if Claim_Report sheet exists
    On Error Resume Next
    Set ws = wb.Sheets("Claim_Report")
    On Error GoTo 0

    If ws Is Nothing Then
        ' Create new sheet if it doesn't exist
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "Claim_Report"
    Else
        ' Clear existing data below row 11 if sheet exists
        If ws.Cells(12, 1).Value <> "" Then
            ws.Range("A12:H" & ws.Cells(ws.Rows.Count, "B").End(xlUp).row).ClearContents
        End If
    End If

    ' === Insert RSL Logo in top left corner (A1) ===
    On Error Resume Next
    InsertRSLLogo ws
    If Err.Number <> 0 Then
        MsgBox "Warning: Could not insert RSL logo in summary report: " & Err.Description, vbExclamation
        Err.Clear
    End If
    On Error GoTo 0

    ' === Insert header text to the right of logo ===
    With ws.Range("C2")
        .Value = "RSL Western District Branch Inc"
        .Font.Bold = True
        .Font.Size = 16
        .HorizontalAlignment = xlLeft
    End With

    With ws.Range("C3")
        .Value = "KILOMETER RATE & ACCOMMODATION"
        .Font.Bold = True
        .Font.Size = 13
        .HorizontalAlignment = xlLeft
    End With

    With ws.Range("C4")
        .Value = "CLAIM FORM"
        .Font.Bold = True
        .Font.Size = 13
        .HorizontalAlignment = xlLeft
    End With

    ' Set up title row (row 11)
    With ws.Range("A11:H11")
        .Value = Array("Attended", "Sub-Branch", "Address", "Total KM's", "Hotel", "Paid Amount", "Total Claim", "Google Map Link")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With

    ' Write summary data starting at row 12 - LEAVE BLANK FOR CHECKBOXES
    Dim i As Long
    For i = 1 To summaryCount
        With ws.Rows(i + 11) ' Start at row 12
            .Cells(1).Value = ""  ' Attended - leave blank for Python checkboxes
            .Cells(2).Value = summaryRows(i, 1) ' Sub-Branch (Short Name)
            .Cells(3).Value = summaryRows(i, 2) ' Address
            .Cells(4).Value = summaryRows(i, 3)
            .Cells(4).NumberFormat = "#,##0"" km"""
            .Cells(5).Value = ""  ' Hotel - leave blank for Python checkboxes
            .Cells(6).Value = "" ' Paid Amount (blank initially)
            .Cells(7).Value = summaryRows(i, 4) ' Total Claim
            .Cells(8).Formula = "=HYPERLINK(""" & summaryRows(i, 5) & """,""Open"")" ' Google Map Link
        End With
    Next i

    ' === Calculate where the TOTAL row will go ===
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).row + 1

    ' === Clean up fonts: Unbold data rows, keep headers and totals bold ===
    Dim dataStart As Long, dataEnd As Long
    dataStart = 12
    dataEnd = lastRow - 1  ' data ends just before TOTAL row

    ' Unbold and normalize all data rows
    With ws.Range("A" & dataStart & ":H" & dataEnd)
        .Font.Bold = False
        .Font.Size = 10
        .Font.Name = "Calibri"
    End With

    ' Re-bold the header row (row 11)
    With ws.Range("A11:H11").Font
        .Bold = True
    End With

    ' Format columns
    With ws
        .Columns("A:A").HorizontalAlignment = xlCenter ' Attended
        .Columns("B:B").HorizontalAlignment = xlCenter ' Sub-Branch
        .Columns("C:C").HorizontalAlignment = xlCenter ' Address
        .Columns("D:D").HorizontalAlignment = xlCenter ' Total KM's
        .Columns("D:D").NumberFormat = "#,##0"" km"""
        .Columns("E:E").HorizontalAlignment = xlCenter ' Hotel
        .Columns("F:F").HorizontalAlignment = xlCenter ' Paid Amount
        .Columns("F:F").NumberFormat = "$#,##0.00"
        .Columns("G:G").HorizontalAlignment = xlCenter ' Total Claim
        .Columns("G:G").NumberFormat = "$#,##0.00"
        .Columns("H:H").HorizontalAlignment = xlCenter ' Google Map Link
    End With

    ' Add totals row
    With ws.Rows(lastRow)
        .Cells(3).Value = "TOTAL:"
        .Cells(3).Font.Bold = True
        .Cells(4).Formula = "=SUM(D12:D" & lastRow - 1 & ")"
        .Cells(4).Font.Bold = True
        .Cells(7).Formula = "=SUM(G12:G" & lastRow - 1 & ")"
        .Cells(7).Font.Bold = True
    End With

    ' Re-bold the TOTAL row (after writing it)
    With ws.Rows(lastRow).Font
        .Bold = True
    End With

    ' === Format G10 with actual rate from Dashboard and apply number format ===
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Sheets("Dashboard")

    With ws.Range("G10")
        .Value = wsDash.Range("D6").Value     ' e.g., $0.88 from Dashboard
        .NumberFormat = "$0.00"" km"""        ' Display like: $0.88 km
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlBottom
    End With

    ' === CRITICAL FIX: Proper page setup to allow all rows to display ===
    With ws.PageSetup
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.25)
        .BottomMargin = Application.InchesToPoints(0.25)
        .HeaderMargin = Application.InchesToPoints(0)
        .FooterMargin = Application.InchesToPoints(0)
        .Orientation = xlPortrait

        ' === KEY FIX: Allow content to span multiple pages if needed ===
        .Zoom = False                  ' Enable "Fit to Pages" mode
        .FitToPagesWide = 1            ' Fit columns to 1 page wide
        .FitToPagesTall = False        ' ⭐ CRITICAL: Don't restrict height - allow multiple pages

        ' Set print area to include ALL data (not just first 15 rows)
        .PrintArea = "A1:H" & lastRow + 2
    End With

    ' Export to PDF
    Dim pdfSummary As String
    pdfSummary = outFolder & "Summary_Report.pdf"
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfSummary, Quality:=xlQualityStandard
End Sub

'============================================================================
' AddCheckboxesToSummaryPDF – Calls Python script to add checkboxes via OCR
'============================================================================
Sub AddCheckboxesToSummaryPDF(pdfPath As String, numDataRows As Long)
    On Error GoTo ErrorHandler

    Dim pythonExe As String
    Dim pythonScript As String
    Dim shellCommand As String
    Dim wsh As Object
    Dim exitCode As Long

    ' Try common Python executable locations
    pythonExe = "python"

    ' Check if Python is available
    Set wsh = CreateObject("WScript.Shell")
    On Error Resume Next
    exitCode = wsh.Run("python --version", 0, True)
    If exitCode <> 0 Then
        ' Try python3
        exitCode = wsh.Run("python3 --version", 0, True)
        If exitCode = 0 Then
            pythonExe = "python3"
        Else
            MsgBox "Python is not installed or not in PATH." & vbCrLf & vbCrLf & _
                   "Please install Python from python.org and ensure it's in your PATH.", vbExclamation
            Exit Sub
        End If
    End If
    On Error GoTo ErrorHandler

    pythonScript = "C:\WDRSL_ClaimForm_Generator\Scripts\replace_markers.py"

    ' Check if Python script exists
    If Dir(pythonScript) = "" Then
        MsgBox "Python script not found at:" & vbCrLf & pythonScript & vbCrLf & vbCrLf & _
               "Please save the replace_markers.py file to this location.", vbExclamation
        Exit Sub
    End If

    ' Build command: python script.py "pdf_path" num_rows
    shellCommand = """" & pythonExe & """ """ & pythonScript & """ """ & pdfPath & """ " & numDataRows

    ' Run Python script and WAIT for completion (True = wait)
    exitCode = wsh.Run(shellCommand, 1, True)  ' 1 = show window so user can see progress

    If exitCode = 0 Then
        Debug.Print "✓ Checkboxes added successfully to: " & pdfPath
    Else
        MsgBox "Warning: Python script returned error code: " & exitCode & vbCrLf & _
               "Checkboxes may not have been added correctly." & vbCrLf & vbCrLf & _
               "Check that Python packages are installed:" & vbCrLf & _
               "  pip install pypdf pdf2image pytesseract pillow", vbExclamation
    End If

    Set wsh = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Error calling Python script:" & vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "Make sure Python and required packages are installed:" & vbCrLf & _
           "  pip install pypdf pdf2image pytesseract pillow" & vbCrLf & vbCrLf & _
           "Also ensure Tesseract OCR and Poppler are installed.", vbCritical
    Err.Clear
End Sub

'============================================================================
' InsertRSLLogo - Places RSL logo in top left corner (cell A1)
'============================================================================
Sub InsertRSLLogo(ws As Worksheet)
    On Error Resume Next
    Dim logoPic As Picture

    ' First remove any existing logo
    For Each logoPic In ws.Pictures
        If logoPic.Name = "RSLLogo" Then
            logoPic.Delete
            Exit For
        End If
    Next logoPic

    ' Insert new logo if file exists
    If Dir(LOGO_PATH) <> "" Then
        Set logoPic = ws.Pictures.Insert(LOGO_PATH)
        With logoPic
            .Name = "RSLLogo"
            ' Position at A1 cell location but keep natural size
            .Left = ws.Range("A1").Left
            .Top = ws.Range("A1").Top
            ' Keep original dimensions
            .Width = .Width  ' Natural width
            .Height = .Height ' Natural height
        End With
    Else
        MsgBox "RSL Logo not found at:" & vbCrLf & LOGO_PATH, vbExclamation
    End If
    On Error GoTo 0
End Sub

Sub InsertClaimFormImagesAndLink(ws As Worksheet, mapPath As String, qrPath As String, routeURL As String)
    On Error GoTo ErrorHandler

    Dim mapPic As Picture
    Dim qrImg As Shape

    ' Remove all old pictures (except logo)
    Dim pic As Picture
    For Each pic In ws.Pictures
        If pic.Name <> "RSLLogo" Then
            pic.Delete
        End If
    Next pic

    ' === ROUTE MAP: 336 x 160 px at A26 WITH BLACK BORDER ===
    If Dir(mapPath) <> "" Then
        Set mapPic = ws.Pictures.Insert(mapPath)
        With mapPic
            .Left = ws.Range("A26").Left
            .Top = ws.Range("A26").Top
            .Width = 336
            .Height = 160
            .Name = "RouteMap"
            .ShapeRange.Line.Visible = msoTrue
            .ShapeRange.Line.ForeColor.RGB = RGB(0, 0, 0)
            .ShapeRange.Line.Weight = 1 ' Border thickness in points
        End With
        mapPic.SendToBack
    Else
        MsgBox "Map image not found at:" & vbCrLf & mapPath, vbExclamation
    End If

    ' === QR CODE: 1.5 x 1.5 cm at E26 ===
    If Dir(qrPath) <> "" Then
        Set qrImg = ws.Shapes.AddPicture( _
            Filename:=qrPath, _
            LinkToFile:=msoFalse, _
            SaveWithDocument:=msoTrue, _
            Left:=ws.Range("H26").Left, _
            Top:=ws.Range("H26").Top, _
            Width:=Application.CentimetersToPoints(1.25), _
            Height:=Application.CentimetersToPoints(1.25))
        qrImg.Name = "QRCode"
        qrImg.ZOrder msoBringToFront
    Else
        MsgBox "QR code not found at:" & vbCrLf & qrPath, vbExclamation
    End If

    ' === Add hyperlink to I33, centred ===
    ws.Hyperlinks.Add Anchor:=ws.Range("I33"), Address:=routeURL, TextToDisplay:="Google Maps route"
    ws.Range("I33").HorizontalAlignment = xlLeft
    With ws.Range("I33").Font
        .Color = vbBlue
    End With

    Exit Sub

ErrorHandler:
    MsgBox "Error inserting images: " & Err.Description, vbExclamation
    Err.Clear
End Sub

'============================================================================
' CombinePDFs – uses pdftk Server to stitch multiple PDFs into one
'============================================================================
Public Function CombinePDFs(pdfCollection As Collection, outputPath As String) As Boolean
    On Error GoTo ErrHandler
    CombinePDFs = False

    ' build a Combined_PDF_Files folder
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim combinedFldr As String
    combinedFldr = fso.GetParentFolderName(outputPath) & "\Combined_PDF_Files"
    If Not fso.FolderExists(combinedFldr) Then fso.CreateFolder combinedFldr

    outputPath = combinedFldr & "\" & fso.GetFileName(outputPath)

    ' locate pdftk
    Dim pdftk As String
    pdftk = "C:\Program Files (x86)\PDFtk Server\bin\pdftk.exe"
    If Dir(pdftk) = "" Then pdftk = "C:\Program Files\PDFtk Server\bin\pdftk.exe"
    If Dir(pdftk) = "" Then
        MsgBox "PDFtk not found. Install PDFtk Server.", vbCritical
        Exit Function
    End If

    ' build file list
    Dim cmd As String, i As Long
    cmd = """" & pdftk & """"
    For i = 1 To pdfCollection.Count
        cmd = cmd & " """ & pdfCollection(i) & """"
    Next i
    cmd = cmd & " cat output """ & outputPath & """"

    ' run it
    Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
    If wsh.Run(cmd, 0, True) = 0 Then
        ' delete originals
        For i = 1 To pdfCollection.Count
            On Error Resume Next: Kill pdfCollection(i): On Error GoTo Er
        Next i
        CombinePDFs = True
    End If

Er:
    Exit Function

ErrHandler:
    MsgBox "Error combining PDFs:" & vbCrLf & Err.Description, vbCritical
End Function

'============================================================================
' Utility Functions – address and matrix lookup, Google Maps URL
'============================================================================
Function GetOriginAddress(originShort As String, wb As Workbook) As String
    Dim wsAddr As Worksheet: Set wsAddr = wb.Sheets("RSL-WD-Sub-Branch_Address_Book")
    Dim i As Long
    For i = 2 To wsAddr.Cells(wsAddr.Rows.Count, "A").End(xlUp).row
        If StrComp(wsAddr.Cells(i, "A").Value, originShort, vbTextCompare) = 0 Then
            GetOriginAddress = wsAddr.Cells(i, "D").Value
            Exit Function
        End If
    Next i
    GetOriginAddress = ""
End Function

Function GetDestAddress(destShort As String, wb As Workbook) As String
    Dim wsAddr As Worksheet: Set wsAddr = wb.Sheets("RSL-WD-Sub-Branch_Address_Book")
    Dim i As Long
    For i = 2 To wsAddr.Cells(wsAddr.Rows.Count, "A").End(xlUp).row
        If StrComp(wsAddr.Cells(i, "A").Value, destShort, vbTextCompare) = 0 Then
            GetDestAddress = wsAddr.Cells(i, "D").Value
            Exit Function
        End If
    Next i
    GetDestAddress = ""
End Function

Function GetMatrixKM(originShort As String, destShort As String, wb As Workbook) As Double
    Dim wsMatrix As Worksheet: Set wsMatrix = wb.Sheets("RSL_Distance_Matrix")
    Dim iRow As Long, iCol As Long
    Dim maxRow As Long, maxCol As Long

    GetMatrixKM = -1 ' default if not found

    maxRow = wsMatrix.Cells(wsMatrix.Rows.Count, "A").End(xlUp).row
    maxCol = wsMatrix.Cells(1, wsMatrix.Columns.Count).End(xlToLeft).Column

    ' Look for origin in column A
    For iRow = 2 To maxRow
        If Trim(wsMatrix.Cells(iRow, 1).Value) = Trim(originShort) Then
            ' Look for destination in row 1
            For iCol = 2 To maxCol
                If Trim(wsMatrix.Cells(1, iCol).Value) = Trim(destShort) Then
                    If IsNumeric(wsMatrix.Cells(iRow, iCol).Value) Then
                        GetMatrixKM = wsMatrix.Cells(iRow, iCol).Value
                        Exit Function
                    Else
                        MsgBox "⚠ KM value is not numeric for: " & originShort & " to " & destShort, vbExclamation
                        Exit Function
                    End If
                End If
            Next iCol
            MsgBox "⚠ Destination not found in matrix: " & destShort, vbCritical
            Exit Function
        End If
    Next iRow

    MsgBox "⚠ Origin not found in matrix: " & originShort, vbCritical
End Function

Function BuildRouteURL(originAddr As String, destAddr As String) As String
    BuildRouteURL = "https://www.google.com/maps/dir/" & Replace(originAddr, " ", "+") & "/" & Replace(destAddr, " ", "+")
End Function
