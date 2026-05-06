Attribute VB_Name = "SearchDashboard"
Option Explicit

' Search sheet layout:
' - B3: query (recipient name)
' - cards start at row 8, one column stack (Column A)

Private Const SHEET_SEARCH As String = "Search"
Private Const CELL_QUERY As String = "B3"
Private Const START_ROW As Long = 10   ' keep header/buttons area safe (rows 1-9)
Private Const CARD_ROWS As Long = 8
Private Const GAP_ROWS As Long = 1
Private Const BASE_ROW_HEIGHT As Double = 18#
Private Const CARD_COL_LEFT As Long = 1   ' A
Private Const CARD_COL_RIGHT As Long = 1  ' A (no shapes, no merges)
Private Const COLOR_BG As Long = 16777215          ' white
Private Const COLOR_BORDER As Long = 13882323      ' RGB(209,213,219)
Private Const COLOR_TEXT As Long = 1907997         ' RGB(29,33,45) approx
Private Const COLOR_HEADER As Long = 1118270       ' unused (kept for tuning)

Private Const PRINT_LAST_COL As String = "A"
Private Const PRINT_TITLE As String = "Order Search"

' Excel treats leading "=" as formula; strip control chars; cap cell length.
Private Function SanitizeCellText(ByVal s As String) As String
    Dim t As String
    t = Replace$(s, Chr$(0), "")
    If Len(t) > 32000 Then t = Left$(t, 32000)
    SanitizeCellText = t
End Function

Public Sub SearchOrders()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_SEARCH)
    
    Dim q As String
    q = Trim$(CStr(ws.Range(CELL_QUERY).Value))
    If Len(q) = 0 Then
        MsgBox "Enter a recipient name in cell B3.", vbInformation
        Exit Sub
    End If
    
    Dim masterPath As String
    masterPath = MasterXlsxPath()
    If Len(Dir$(masterPath)) = 0 Then
        MsgBox "Cannot find master.xlsx: " & masterPath, vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ClearCards ws
    PrepareSheetLayout ws
    AppendQueryHeader ws, q, True
    
    Dim wb As Workbook
    Set wb = Workbooks.Open(masterPath, ReadOnly:=True, UpdateLinks:=False, AddToMru:=False)
    
    Dim ordersWs As Worksheet, itemsWs As Worksheet
    Set ordersWs = wb.Worksheets("orders")
    Set itemsWs = wb.Worksheets("items")
    
    Dim ordersArr As Variant, itemsArr As Variant
    ordersArr = ordersWs.UsedRange.Value2
    itemsArr = itemsWs.UsedRange.Value2
    
    Dim colOrders As Object, colItems As Object
    Set colOrders = HeaderMap(ordersArr)
    Set colItems = HeaderMap(itemsArr)
    
    Dim itemsByOrder As Object
    Set itemsByOrder = BuildItemsByOrder(itemsArr, colItems)
    
    Dim matches As Collection
    Set matches = FindMatchingOrders(ordersArr, colOrders, itemsByOrder, q)
    
    wb.Close SaveChanges:=False
    
    RenderMatches ws, matches
    ApplyPrintLayout ws
    
CleanUp:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub AppendSearchOrders()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_SEARCH)
    
    Dim q As String
    q = Trim$(CStr(ws.Range(CELL_QUERY).Value))
    If Len(q) = 0 Then
        MsgBox "Enter a recipient name in cell B3.", vbInformation
        Exit Sub
    End If
    
    Dim masterPath As String
    masterPath = MasterXlsxPath()
    If Len(Dir$(masterPath)) = 0 Then
        MsgBox "Cannot find master.xlsx: " & masterPath, vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    PrepareSheetLayout ws
    AppendQueryHeader ws, q, False
    
    Dim wb As Workbook
    Set wb = Workbooks.Open(masterPath, ReadOnly:=True, UpdateLinks:=False, AddToMru:=False)
    
    Dim ordersWs As Worksheet, itemsWs As Worksheet
    Set ordersWs = wb.Worksheets("orders")
    Set itemsWs = wb.Worksheets("items")
    
    Dim ordersArr As Variant, itemsArr As Variant
    ordersArr = ordersWs.UsedRange.Value2
    itemsArr = itemsWs.UsedRange.Value2
    
    Dim colOrders As Object, colItems As Object
    Set colOrders = HeaderMap(ordersArr)
    Set colItems = HeaderMap(itemsArr)
    
    Dim itemsByOrder As Object
    Set itemsByOrder = BuildItemsByOrder(itemsArr, colItems)
    
    Dim matches As Collection
    Set matches = FindMatchingOrders(ordersArr, colOrders, itemsByOrder, q)
    
    wb.Close SaveChanges:=False
    
    RenderMatches ws, matches
    ApplyPrintLayout ws
    
CleanUp:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub ResetSearch()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_SEARCH)
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ws.Range(CELL_QUERY).Value = ""
    ClearCards ws
    PrepareSheetLayout ws
    ApplyPrintLayout ws
    
CleanUp:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Sub SetupButtons()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_SEARCH)
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ' Delete existing buttons (by name prefix)
    Dim shp As Shape
    For Each shp In ws.Shapes
        If Left$(shp.Name, 9) = "btnSearch" Or Left$(shp.Name, 8) = "btnReset" Then
            shp.Delete
        End If
    Next shp
    
    Dim left As Double, top As Double, w As Double, h As Double
    ' Place buttons in column A so hiding other columns won't hide them
    left = ws.Range("A2").Left
    top = ws.Range("A2").Top
    w = 90
    h = 28
    
    Dim b1 As Shape, b2 As Shape, b3 As Shape
    Set b1 = ws.Shapes.AddShape(msoShapeRoundedRectangle, left, top, w, h)
    b1.Name = "btnSearch"
    b1.TextFrame2.TextRange.Text = "Search"
    b1.OnAction = "SearchDashboard.SearchOrders"
    b1.Fill.ForeColor.RGB = RGB(17, 24, 39)
    b1.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    b1.TextFrame2.TextRange.Font.Size = 11
    
    Set b2 = ws.Shapes.AddShape(msoShapeRoundedRectangle, left + w + 10, top, w, h)
    b2.Name = "btnAppend"
    b2.TextFrame2.TextRange.Text = "Append"
    b2.OnAction = "SearchDashboard.AppendSearchOrders"
    b2.Fill.ForeColor.RGB = RGB(59, 130, 246)
    b2.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    b2.TextFrame2.TextRange.Font.Size = 11
    
    Set b3 = ws.Shapes.AddShape(msoShapeRoundedRectangle, left + (w + 10) * 2, top, w, h)
    b3.Name = "btnReset"
    b3.TextFrame2.TextRange.Text = "Reset"
    b3.OnAction = "SearchDashboard.ResetSearch"
    b3.Fill.ForeColor.RGB = RGB(229, 231, 235)
    b3.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(17, 24, 39)
    b3.TextFrame2.TextRange.Font.Size = 11
    
CleanUp:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Private Sub AppendQueryHeader(ByVal ws As Worksheet, ByVal q As String, ByVal clearMode As Boolean)
    Dim r As Long
    If clearMode Then
        r = START_ROW
    Else
        r = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 2
        If r < START_ROW Then r = START_ROW
    End If
    ' Need row r+1 for spacer; keep r inside sheet bounds (avoids 1004 on With/Cells).
    If r < 1 Then r = 1
    If r > ws.Rows.Count - 1 Then r = ws.Rows.Count - 1
    
    ' Avoid hardcoded non-ASCII strings (can break on .bas import in some environments).
    ' Use label from the sheet if provided; fall back to English.
    Dim label As String
    label = Trim$(CStr(ws.Cells(6, 1).Value))
    If Len(label) = 0 Then label = "QUERY"
    
    Dim hdr As Range
    Set hdr = ws.Cells(r, 1)
    On Error Resume Next
    hdr.MergeArea.UnMerge
    On Error GoTo 0
    hdr.NumberFormat = "@"
    Dim line As String
    line = "=== " & SanitizeCellText(label) & ": " & SanitizeCellText(q) & "  (" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & ") ==="
    hdr.Value2 = line
    hdr.Font.Bold = True
    hdr.Font.Color = RGB(17, 24, 39)
    hdr.Interior.Color = RGB(243, 244, 246)

    ' One blank spacer row so cards never collide with headers
    ws.Cells(r + 1, 1).ClearContents
    ws.Rows(r).RowHeight = 22
    ws.Rows(r + 1).RowHeight = 10
    
    ' Move START_ROW down for the first card render
    If clearMode Then
        ' leave as-is, RenderMatches will place after last used row
    End If
End Sub

Private Sub ApplyPrintLayout(ByVal ws As Worksheet)
    ' A4 print-friendly layout
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterVertically = False
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.6)
        .BottomMargin = Application.InchesToPoints(0.6)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
    End With
    
    ' Print area: from A1 to last used row in A
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < START_ROW Then lastRow = START_ROW
    ws.PageSetup.PrintArea = "$A$1:$" & PRINT_LAST_COL & "$" & CStr(lastRow)
End Sub

Private Sub PrepareSheetLayout(ByVal ws As Worksheet)
    ' Make Column A wide for A4 readability and hide unused columns
    ' Ensure columns are visible (users reported A~I getting hidden)
    ws.Columns("A:I").Hidden = False
    ws.Columns("A").ColumnWidth = 72
    ' Keep nearby columns narrow but visible for manual edits if needed
    ws.Columns("B:I").ColumnWidth = 10
    ws.Range("A:A").Font.Name = "Malgun Gothic"

    ' Reserve top area for inputs/buttons; keep row heights stable
    ws.Rows("1:9").RowHeight = 20
End Sub

Private Function MasterXlsxPath() As String
    ' Robust path resolution:
    ' - If workbook is saved under ...\output, master is usually ...\output\master.xlsx (same folder)
    ' - If workbook is saved elsewhere, master is usually ...\output\master.xlsx under workbook folder
    ' - Also check parent folder's output (useful when workbook is inside output)
    Dim base As String
    base = ThisWorkbook.Path
    If Len(base) = 0 Then base = CurDir$
    
    Dim p1 As String, p2 As String, p3 As String
    p1 = base & Application.PathSeparator & "master.xlsx"
    
    ' If workbook is already inside ...\output, do NOT append output again.
    If LCase$(Right$(base, 6)) = "output" Then
        p2 = p1
    Else
        p2 = base & Application.PathSeparator & "output" & Application.PathSeparator & "master.xlsx"
    End If
    p3 = ParentDir(base) & Application.PathSeparator & "output" & Application.PathSeparator & "master.xlsx"
    
    If Len(Dir$(p1)) > 0 Then
        MasterXlsxPath = p1
    ElseIf Len(Dir$(p2)) > 0 Then
        MasterXlsxPath = p2
    ElseIf Len(Dir$(p3)) > 0 Then
        MasterXlsxPath = p3
    Else
        MasterXlsxPath = p2
    End If
End Function

Private Function ParentDir(ByVal path As String) As String
    Dim i As Long
    i = InStrRev(path, Application.PathSeparator)
    If i <= 0 Then
        ParentDir = path
    Else
        ParentDir = Left$(path, i - 1)
    End If
End Function

Private Sub ClearCards(ByVal ws As Worksheet)
    ' Older versions may have merged cells across A:H which can cause .Clear to fail.
    Dim whole As Range
    Set whole = ws.Range("A" & START_ROW & ":H2000")
    On Error Resume Next
    whole.UnMerge
    On Error GoTo 0
    
    Dim area As Range
    Set area = ws.Range("A" & START_ROW & ":A2000")
    On Error Resume Next
    area.ClearContents
    area.ClearFormats
    On Error GoTo 0
    area.Interior.Pattern = xlNone
    area.Borders.LineStyle = xlNone
End Sub

Private Function HeaderMap(ByVal arr As Variant) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    Dim c As Long
    For c = 1 To UBound(arr, 2)
        If Len(Trim$(CStr(arr(1, c)))) > 0 Then
            dict(LCase$(Trim$(CStr(arr(1, c))))) = c
        End If
    Next c
    Set HeaderMap = dict
End Function

Private Function BuildItemsByOrder(ByVal itemsArr As Variant, ByVal col As Object) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    Dim r As Long
    For r = 2 To UBound(itemsArr, 1)
        Dim ok As String
        ok = CStr(itemsArr(r, col("order_key")))
        If Len(ok) = 0 Then GoTo ContinueR
        
        Dim line As String
        line = FormatItemLine(itemsArr, col, r)
        
        If Not dict.Exists(ok) Then
            dict(ok) = line
        Else
            dict(ok) = dict(ok) & vbLf & line
        End If
ContinueR:
    Next r
    
    Set BuildItemsByOrder = dict
End Function

Private Function FormatItemLine(ByVal itemsArr As Variant, ByVal col As Object, ByVal r As Long) As String
    Dim p As String, s As String, qty As String
    Dim bc As String, lc As String, opt As String
    p = CStr(itemsArr(r, col("product")))
    s = CStr(itemsArr(r, col("size")))
    qty = CStr(itemsArr(r, col("qty")))
    If Len(qty) = 0 Then qty = "0"
    
    bc = ""
    lc = ""
    opt = ""
    On Error Resume Next
    If col.Exists("bookshelf_color") Then bc = CStr(itemsArr(r, col("bookshelf_color")))
    If col.Exists("leg_color") Then lc = CStr(itemsArr(r, col("leg_color")))
    If col.Exists("options_raw") Then opt = CStr(itemsArr(r, col("options_raw")))
    On Error GoTo 0
    
    Dim extra As String
    extra = ""
    If Len(Trim$(bc)) > 0 Then extra = extra & " / " & bc
    If Len(Trim$(lc)) > 0 Then extra = extra & " / " & lc
    If Len(Trim$(opt)) > 0 Then extra = extra & " / " & opt
    
    FormatItemLine = "- " & p & " / " & s & extra & "  x" & qty
End Function

Private Function FindMatchingOrders(ByVal ordersArr As Variant, ByVal col As Object, ByVal itemsByOrder As Object, ByVal q As String) As Collection
    Dim res As New Collection
    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    
    Dim r As Long
    For r = 2 To UBound(ordersArr, 1)
        Dim recipient As String
        recipient = CStr(ordersArr(r, col("recipient")))
        If InStr(1, recipient, q, vbTextCompare) = 0 Then GoTo ContinueR

        Dim ok As String
        ok = CStr(ordersArr(r, col("order_key")))
        If Len(ok) = 0 Then GoTo ContinueR
        If seen.Exists(ok) Then GoTo ContinueR
        seen(ok) = True
        
        Dim o As Object
        Set o = CreateObject("Scripting.Dictionary")
        o("order_key") = ok
        o("source_file") = CStr(ordersArr(r, col("source_file")))
        o("order_no") = CStr(ordersArr(r, col("order_no")))
        o("recipient") = recipient
        o("outbound_due") = CStr(ordersArr(r, col("outbound_due_raw")))
        o("purchase_date") = CStr(ordersArr(r, col("purchase_date_raw")))
        o("ship_method") = CStr(ordersArr(r, col("ship_method")))
        o("address") = CStr(ordersArr(r, col("address")))
        o("phone") = CStr(ordersArr(r, col("phone")))
        o("ship_request") = CStr(ordersArr(r, col("ship_request")))
        
        Dim itemsText As String
        If itemsByOrder.Exists(CStr(o("order_key"))) Then itemsText = itemsByOrder(CStr(o("order_key"))) Else itemsText = ""
        
        Dim payload As Object
        Set payload = CreateObject("Scripting.Dictionary")
        Set payload("order") = o
        payload("itemsText") = itemsText
        res.Add payload
ContinueR:
    Next r
    
    Set FindMatchingOrders = res
End Function

Private Sub RenderMatches(ByVal ws As Worksheet, ByVal matches As Collection)
    Dim i As Long
    Dim curRow As Long
    curRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    If curRow < START_ROW Then curRow = START_ROW
    
    For i = 1 To matches.Count
        Dim block As Object
        Set block = matches(i)

        Dim hRows As Long
        hRows = CardHeightRows(block)
        RenderCard ws, curRow, CARD_COL_LEFT, block, hRows, i
        ' Use actual last used row to guarantee continuous stacking,
        ' even if row height/contents differ from estimated hRows.
        curRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + GAP_ROWS + 1
    Next i
End Sub

Private Function CardHeightRows(ByVal block As Object) As Long
    Dim itemsText As String
    itemsText = CStr(block("itemsText"))

    Dim lines As Long
    If Len(itemsText) = 0 Then
        lines = 0
    Else
        lines = UBound(Split(itemsText, vbLf)) + 1
    End If

    ' 헤더 줄 수(고정) + 품목 줄 수(가변)
    Dim h As Long
    h = 10 + lines
    If h < CARD_ROWS Then h = CARD_ROWS
    If h > 60 Then h = 60 ' 너무 커지는 것 방지
    CardHeightRows = h
End Function

Private Sub RenderCard(ByVal ws As Worksheet, ByVal r0 As Long, ByVal c0 As Long, ByVal block As Object, ByVal hRows As Long, ByVal cardIndex As Long)
    Dim o As Object
    Set o = block("order")
    
    Dim itemsText As String
    itemsText = CStr(block("itemsText"))
    
    Dim header As String
    header = "Recipient: " & CStr(o("recipient")) & vbLf & _
             "Ship: " & CStr(o("ship_method")) & " / OrderNo: " & CStr(o("order_no")) & vbLf & _
             "Outbound: " & CStr(o("outbound_due")) & " / Purchase: " & CStr(o("purchase_date")) & vbLf & _
             "Phone: " & CStr(o("phone")) & vbLf & _
             "Address: " & CStr(o("address")) & vbLf & _
             "Request: " & CStr(o("ship_request")) & vbLf & _
             "File: " & CStr(o("source_file")) & vbLf & _
             "----------------" & vbLf

    Dim textAll As String
    textAll = header & itemsText
    
    ' Write into cells only (no shapes, no merges)
    Dim rr As Long
    For rr = r0 To r0 + hRows - 1
        ws.Rows(rr).RowHeight = BASE_ROW_HEIGHT
    Next rr

    Dim cardRange As Range
    Set cardRange = ws.Range(ws.Cells(r0, 1), ws.Cells(r0 + hRows - 1, 1))
    cardRange.Interior.Color = COLOR_BG
    cardRange.Font.Name = "Malgun Gothic"
    cardRange.Font.Size = 10
    cardRange.Font.Color = COLOR_TEXT
    cardRange.WrapText = True
    cardRange.VerticalAlignment = xlTop
    cardRange.HorizontalAlignment = xlLeft

    ' Borders around the block
    With cardRange.Borders
        .LineStyle = xlContinuous
        .Color = COLOR_BORDER
        .Weight = xlThin
    End With

    ws.Cells(r0, 1).Value = textAll
    ws.Rows(r0 & ":" & (r0 + hRows - 1)).AutoFit
End Sub

