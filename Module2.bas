Attribute VB_Name = "Module2"
Sub importTextFiles()
    Application.ScreenUpdating = False
    
    Dim newWorkbook As Workbook
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim line As String
    Dim lineData() As String
    Dim folderPath As String
    Dim savePath As String
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    
    ' Get the folder path containing this workbook
    folderPath = ThisWorkbook.Path & "\"
    
    ' Create FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Get the folder object
    Set folder = fso.GetFolder(folderPath)
    
    ' Loop through each file in the folder
    For Each file In folder.Files
        If file.Name Like "*.txt" Then
            ' Create a new workbook for the processed data
            Set newWorkbook = Application.Workbooks.Add
            Set ws = newWorkbook.Sheets(1)
            
            ' Rename the worksheet to match the file name
            ws.Name = Left(file.Name, InStrRev(file.Name, ".") - 1)
            
            ' Write the file name in cell A1
            ws.Range("A1").Value = file.Name
            ws.Range("A1").Font.Bold = True
            ws.Range("A1").Font.Size = 14
            ws.Range("A1").HorizontalAlignment = xlGeneral
            ws.Range("A1").VerticalAlignment = xlBottom
            ws.Range("A1").Merge
            
            ' Set the column format to Text to preserve original data format
            ws.Columns("A:Z").NumberFormat = "@"
            rowIndex = 2 ' Start the data from row 2
            
            ' Open the .txt file
            Open file.Path For Input As #1
            
            ' Loop through each line in the .txt file
            Do Until EOF(1)
                Line Input #1, line ' Read the current line from the .txt file
                
                ' Split the line into individual cells based on a delimiter (e.g., tab or space)
                lineData = Split(line, vbTab) ' Change delimiter if needed
                
                ' Loop through the data in the line and populate the cells in the worksheet
                For colIndex = LBound(lineData) To UBound(lineData)
                    ws.Cells(rowIndex, colIndex + 1).Value = lineData(colIndex) ' Place data into respective columns
                Next colIndex
                
                rowIndex = rowIndex + 1 ' Move to the next row
            Loop
            
            ' Close the file after reading
            Close #1
            
            ' Set the number of rows
            lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
            
            ' Apply formatting to the imported worksheet
            ws.ListObjects.Add(xlSrcRange, ws.Range("$A$2:$Z" & lastRow), , xlYes).Name = "Tableau1"
            ws.Range("Tableau1[#All]").Select
            ws.ListObjects("Tableau1").TableStyle = "TableStyleLight1"
            With Selection.Font
                .Name = "Calibri"
                .Size = 12
                .Strikethrough = False
                .Superscript = False
                .Subscript = False
                .OutlineFont = False
                .Shadow = False
                .Underline = xlUnderlineStyleNone
                .ThemeColor = xlThemeColorLight1
                .TintAndShade = 0
                .ThemeFont = xlThemeFontMinor
            End With
            
            ' Copy the contents of column R to column Y
            ws.Columns("S:S").Copy
            ws.Columns("Z:Z").PasteSpecial Paste:=xlPasteValues

            ' Adjust column widths
            ws.Columns("A:A").ColumnWidth = 5
            ws.Columns("B:B").EntireColumn.AutoFit
            ws.Columns("C:C").EntireColumn.AutoFit
            ws.Columns("E:E").EntireColumn.AutoFit
            ws.Columns("G:G").ColumnWidth = 40
            ws.Columns("J:J").EntireColumn.AutoFit
            ws.Columns("P:P").EntireColumn.AutoFit
            ws.Columns("Q:Q").ColumnWidth = 25
            ws.Columns("O:O").ColumnWidth = 32.86
            ws.Columns("T:T").ColumnWidth = 8
            ws.Columns("U:U").ColumnWidth = 8
            ws.Columns("Y:Y").ColumnWidth = 14
            ws.Columns("Z:Z").ColumnWidth = 24


            ' Hide unnecessary columns
            ws.Columns("F:F").EntireColumn.Hidden = True
            ws.Columns("H:H").EntireColumn.Hidden = True
            ws.Columns("I:I").EntireColumn.Hidden = True
            ws.Columns("K:O").EntireColumn.Hidden = True
            ws.Columns("R:S").EntireColumn.Hidden = True
            ws.Columns("W:W").EntireColumn.Hidden = True

            ' Apply bold to column S
            ws.Columns("T:T").Font.Bold = True
            ' Formatting colors
            Columns("X:X").Select
    Selection.FormatConditions.Add Type:=xlTextString, String:="benign", _
        TextOperator:=xlContains
    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 5287936
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).StopIfTrue = False
    Selection.FormatConditions.Add Type:=xlTextString, String:= _
        "likely benign", TextOperator:=xlContains
    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 5296274
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).StopIfTrue = False
    Selection.FormatConditions.Add Type:=xlTextString, String:= _
        "uncertain significance", TextOperator:=xlContains
    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).StopIfTrue = False
    Selection.FormatConditions.Add Type:=xlTextString, String:= _
        "likely pathogenic", TextOperator:=xlContains
    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 36607
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).StopIfTrue = False
    Selection.FormatConditions.Add Type:=xlTextString, String:="pathogenic", _
        TextOperator:=xlContains
    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 255
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).StopIfTrue = False
            
            ' Apply AutoFilters
            ws.ListObjects("Tableau1").Range.AutoFilter Field:=22, Criteria1:="distinct"
            
            ' IMPRESSION
    Application.PrintCommunication = True
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .PrintTitleRows = ""
        .PrintTitleColumns = ""
    End With
    Application.PrintCommunication = True
    ActiveSheet.PageSetup.PrintArea = ""
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .LeftHeader = ""
        .CenterHeader = ""
        .RightHeader = ""
        .LeftFooter = ""
        .CenterFooter = ""
        .RightFooter = ""
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.75)
        .BottomMargin = Application.InchesToPoints(0.75)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
        .PrintHeadings = False
        .PrintGridlines = False
        .PrintComments = xlPrintNoComments
        .CenterHorizontally = False
        .CenterVertically = False
        .Orientation = xlLandscape
        .Draft = False
        .PaperSize = xlPaperA4
        .FirstPageNumber = xlAutomatic
        .Order = xlDownThenOver
        .BlackAndWhite = False
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintErrors = xlPrintErrorsDisplayed
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .ScaleWithDocHeaderFooter = True
        .AlignMarginsHeaderFooter = True
        .EvenPage.LeftHeader.Text = ""
        .EvenPage.CenterHeader.Text = ""
        .EvenPage.RightHeader.Text = ""
        .EvenPage.LeftFooter.Text = ""
        .EvenPage.CenterFooter.Text = ""
        .EvenPage.RightFooter.Text = ""
        .FirstPage.LeftHeader.Text = ""
        .FirstPage.CenterHeader.Text = ""
        .FirstPage.RightHeader.Text = ""
        .FirstPage.LeftFooter.Text = ""
        .FirstPage.CenterFooter.Text = ""
        .FirstPage.RightFooter.Text = ""
    End With
    Application.PrintCommunication = True
            
            ' Save the new workbook as a .xlsx file in the same folder as the .txt file
            savePath = folderPath & Left(file.Name, Len(file.Name) - 4) & ".xlsx" ' Remove .txt extension and save as .xlsx
            newWorkbook.SaveAs Filename:=savePath, FileFormat:=xlOpenXMLWorkbook ' Save as .xlsx
            
            ' If the checkbox is checked print the file
            If ThisWorkbook.Sheets("Feuil1").CheckBoxes("Check Box 5").Value = xlOn Then
                ActiveSheet.PrintOut
            End If
                    
            ' Close the new workbook
            newWorkbook.Close SaveChanges:=False
        End If
    Next file
    
    Application.ScreenUpdating = True
End Sub

