Attribute VB_Name = "Module1"
Option Explicit

Sub CountTrades()
    Dim ws As Worksheet
    Dim lastRow As Long

    Set ws = ThisWorkbook.Worksheets("Data")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    MsgBox "Trade Counts = " & (lastRow - 1)
End Sub

Sub InspectRow2()
    Dim ws As Worksheet
    Dim col As Long
    Dim msg As String

    Set ws = ThisWorkbook.Worksheets("Data")

    For col = 1 To 13
        msg = msg & ws.Cells(1, col).Value & " = " & _
              ws.Cells(2, col).Value & "   [" & _
              TypeName(ws.Cells(2, col).Value) & "]" & vbNewLine
    Next col

    MsgBox msg
End Sub

Function FindCol(ws As Worksheet, headerName As String) As Long
    Dim lastCol As Long, c As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If Trim(ws.Cells(1, c).Value) = headerName Then
            FindCol = c
            Exit Function
        End If
    Next c

    Err.Raise vbObjectError + 1, , "Column not found: " & headerName
End Function

Function GetOrAddCol(ws As Worksheet, headerName As String) As Long
    Dim lastCol As Long, c As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If Trim(ws.Cells(1, c).Value) = headerName Then
            GetOrAddCol = c
            Exit Function
        End If
    Next c

    ws.Cells(1, lastCol + 1).Value = headerName
    GetOrAddCol = lastCol + 1
End Function

Sub CleanData()
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, nonUsdt As Long
    Dim colTime As Long, colSide As Long, colFee As Long, colPnl As Long
    Dim colFeeUsdt As Long, colPos As Long, colMonth As Long, colCheck As Long
    Dim feeText As String, sideText As String, pnl As Double

    On Error GoTo Fail
    Set ws = ThisWorkbook.Worksheets("Data")

    ' Find input columns by header name
    colTime = FindCol(ws, "Time")
    colSide = FindCol(ws, "Side")
    colFee = FindCol(ws, "Fee")
    colPnl = FindCol(ws, "Realized Profit")

    ' Find or create helper columns
    colFeeUsdt = GetOrAddCol(ws, "FeeUSDT")
    colPos = GetOrAddCol(ws, "Position")
    colMonth = GetOrAddCol(ws, "Month")
    colCheck = GetOrAddCol(ws, "FeeCheck")

    lastRow = ws.Cells(ws.Rows.Count, colTime).End(xlUp).Row
    ws.Columns(colMonth).NumberFormat = "@"

    For r = 2 To lastRow
        ' 1) Fee: text -> number
        feeText = Trim(ws.Cells(r, colFee).Value)
        ws.Cells(r, colFeeUsdt).Value = Val(feeText)
        If Right(feeText, 4) = "USDT" Then
            ws.Cells(r, colCheck).Value = "OK"
        Else
            ws.Cells(r, colCheck).Value = "NON-USDT"
            nonUsdt = nonUsdt + 1
        End If

        ' 2) Position: LONG or SHORT
        pnl = ws.Cells(r, colPnl).Value
        sideText = UCase(Trim(ws.Cells(r, colSide).Value))
        If pnl = 0 Then
            If sideText = "BUY" Then ws.Cells(r, colPos).Value = "LONG" Else ws.Cells(r, colPos).Value = "SHORT"
        Else
            If sideText = "SELL" Then ws.Cells(r, colPos).Value = "LONG" Else ws.Cells(r, colPos).Value = "SHORT"
        End If

        ' 3) Month as text, e.g. 2026-12
        ws.Cells(r, colMonth).Value = Year(ws.Cells(r, colTime).Value) & "-" & _
                                      Format(Month(ws.Cells(r, colTime).Value), "00")
    Next r

    MsgBox "Rows cleaned: " & (lastRow - 1) & vbNewLine & _
           "Non-USDT fees: " & nonUsdt
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

Sub BuildSummary()
    Dim wsD As Worksheet, wsR As Worksheet
    Dim lastRow As Long, r As Long, outRow As Long
    Dim colPnl As Long, colFeeUsdt As Long, colPos As Long, colMonth As Long
    Dim months As New Collection
    Dim m As Variant, s As Variant
    Dim pnl As Double
    Dim trades As Long, wins As Long, gross As Double, fees As Double
    Dim totTrades As Long, totWins As Long, totGross As Double, totFees As Double
    Dim checkGross As Double, checkFees As Double

    On Error GoTo Fail
    Set wsD = ThisWorkbook.Worksheets("Data")
    Set wsR = ThisWorkbook.Worksheets("Report")

    colPnl = FindCol(wsD, "Realized Profit")
    colFeeUsdt = FindCol(wsD, "FeeUSDT")
    colPos = FindCol(wsD, "Position")
    colMonth = FindCol(wsD, "Month")
    lastRow = wsD.Cells(wsD.Rows.Count, colPnl).End(xlUp).Row

    ' 1) Collect unique months
    On Error Resume Next
    For r = 2 To lastRow
        months.Add wsD.Cells(r, colMonth).Value, CStr(wsD.Cells(r, colMonth).Value)
    Next r
    On Error GoTo Fail
    
    ' 2) Prepare report sheet
    wsR.Cells.Clear
    wsR.Range("A1").Value = "Trade Report"
    wsR.Range("A1").Font.Bold = True
    wsR.Range("A1").Font.Size = 14
    wsR.Range("A3:H3").Value = Array("Month", "Side", "Trades", "Wins", "Win Rate", _
                                     "Gross PnL", "Fees", "Net PnL")
    wsR.Range("A3:H3").Font.Bold = True

    ' 3) One row per month x side
    outRow = 4
    For Each m In months
        For Each s In Array("LONG", "SHORT")
            trades = 0: wins = 0: gross = 0: fees = 0

            For r = 2 To lastRow
                If wsD.Cells(r, colMonth).Value = m And wsD.Cells(r, colPos).Value = s Then
                    pnl = wsD.Cells(r, colPnl).Value
                    gross = gross + pnl
                    fees = fees + wsD.Cells(r, colFeeUsdt).Value
                    If pnl <> 0 Then trades = trades + 1
                    If pnl > 0 Then wins = wins + 1
                End If
            Next r

            wsR.Cells(outRow, "A").NumberFormat = "@"
            wsR.Cells(outRow, "A").Value = m
            wsR.Cells(outRow, "B").Value = s
            wsR.Cells(outRow, "C").Value = trades
            wsR.Cells(outRow, "D").Value = wins
            If trades > 0 Then
                wsR.Cells(outRow, "E").Value = wins / trades
            Else
                wsR.Cells(outRow, "E").Value = 0
            End If
            wsR.Cells(outRow, "F").Value = gross
            wsR.Cells(outRow, "G").Value = fees
            wsR.Cells(outRow, "H").Value = gross - fees

            totTrades = totTrades + trades
            totWins = totWins + wins
            totGross = totGross + gross
            totFees = totFees + fees
            outRow = outRow + 1
        Next s
    Next m

    ' 4) Sort by month, then side
    wsR.Range("A3:H" & outRow - 1).Sort _
        Key1:=wsR.Range("A3"), Order1:=xlAscending, _
        Key2:=wsR.Range("B3"), Order2:=xlAscending, Header:=xlYes

    ' 5) Total row
    wsR.Cells(outRow, "A").Value = "TOTAL"
    wsR.Cells(outRow, "C").Value = totTrades
    wsR.Cells(outRow, "D").Value = totWins
    If totTrades > 0 Then wsR.Cells(outRow, "E").Value = totWins / totTrades
    wsR.Cells(outRow, "F").Value = totGross
    wsR.Cells(outRow, "G").Value = totFees
    wsR.Cells(outRow, "H").Value = totGross - totFees
    wsR.Rows(outRow).Font.Bold = True

    ' 6) Number formats
    wsR.Range("E4:E" & outRow).NumberFormat = "0.0%"
    wsR.Range("F4:H" & outRow).NumberFormat = "#,##0.00"
    wsR.Columns("A:H").AutoFit
    wsR.Columns("C:H").ColumnWidth = 11

    ' 7) Self-check against raw data
    checkGross = WorksheetFunction.Sum(wsD.Range(wsD.Cells(2, colPnl), wsD.Cells(lastRow, colPnl)))
    checkFees = WorksheetFunction.Sum(wsD.Range(wsD.Cells(2, colFeeUsdt), wsD.Cells(lastRow, colFeeUsdt)))

    MsgBox "Report done." & vbNewLine & _
           "Gross check: " & IIf(Abs(checkGross - totGross) < 0.000001, "OK", "MISMATCH") & vbNewLine & _
           "Fee check: " & IIf(Abs(checkFees - totFees) < 0.000001, "OK", "MISMATCH")
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub

Function ImportCSV() As Boolean
    Dim filePath As Variant
    Dim wbCsv As Workbook
    Dim wsD As Worksheet

    On Error GoTo Fail
    filePath = Application.GetOpenFilename("CSV Files (*.csv), *.csv", , "Select Binance trade history")
    If VarType(filePath) = vbBoolean Then Exit Function

    Set wsD = ThisWorkbook.Worksheets("Data")
    Application.ScreenUpdating = False

    Set wbCsv = Workbooks.Open(Filename:=filePath, Local:=True)
    wsD.Cells.Clear
    wbCsv.Worksheets(1).UsedRange.Copy Destination:=wsD.Range("A1")
    wbCsv.Close SaveChanges:=False

    Application.ScreenUpdating = True
    ImportCSV = True
    Exit Function

Fail:
    Application.ScreenUpdating = True
    If Not wbCsv Is Nothing Then wbCsv.Close SaveChanges:=False
    MsgBox "Import failed: " & Err.Description, vbCritical
End Function

Sub BuildChart()
    Dim wsR As Worksheet
    Dim lastRow As Long, i As Long, outRow As Long
    Dim co As ChartObject

    On Error GoTo Fail
    Set wsR = ThisWorkbook.Worksheets("Report")
    lastRow = wsR.Cells(wsR.Rows.Count, "A").End(xlUp).Row

    ' 1) Remove old charts
    Do While wsR.ChartObjects.Count > 0
        wsR.ChartObjects(1).Delete
    Loop

    ' 2) Chart table: Month | LONG Net | SHORT Net
    wsR.Range("J3:L3").Value = Array("Month", "LONG Net", "SHORT Net")
    wsR.Range("J3:L3").Font.Bold = True
    outRow = 4
    For i = 4 To lastRow - 1 Step 2
        wsR.Cells(outRow, "J").NumberFormat = "@"
        wsR.Cells(outRow, "J").Value = wsR.Cells(i, "A").Value
        wsR.Cells(outRow, "K").Value = wsR.Cells(i, "H").Value
        wsR.Cells(outRow, "L").Value = wsR.Cells(i + 1, "H").Value
        outRow = outRow + 1
    Next i
    wsR.Range("K4:L" & outRow - 1).NumberFormat = "#,##0.00"
    wsR.Columns("J:L").AutoFit

    ' 3) Create chart below the chart table
    Set co = wsR.ChartObjects.Add( _
        Left:=wsR.Range("J" & outRow + 1).Left, _
        Top:=wsR.Range("J" & outRow + 1).Top, _
        Width:=420, Height:=250)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsR.Range("J3:L" & outRow - 1)
        .HasTitle = True
        .ChartTitle.Text = "Net PnL by Month (USDT)"
        .Axes(xlCategory).TickLabelPosition = xlTickLabelPositionLow
    End With
    Exit Sub

Fail:
    MsgBox "Chart failed: " & Err.Description, vbCritical
End Sub

Function GetOrAddSheet(sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrAddSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If GetOrAddSheet Is Nothing Then
        Set GetOrAddSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrAddSheet.Name = sheetName
    End If
End Function

Sub WriteTrip(ws As Worksheet, ByRef outRow As Long, sym As String, side As String, _
              openT As Date, closeT As Date, fills As Long, gross As Double, fee As Double)
    ws.Cells(outRow, 1).Value = sym
    ws.Cells(outRow, 2).Value = side
    ws.Cells(outRow, 3).Value = openT
    ws.Cells(outRow, 4).Value = closeT
    ws.Cells(outRow, 5).NumberFormat = "@"
    ws.Cells(outRow, 5).Value = Year(closeT) & "-" & Format(Month(closeT), "00")
    ws.Cells(outRow, 6).Value = fills
    ws.Cells(outRow, 7).Value = gross
    ws.Cells(outRow, 8).Value = fee
    ws.Cells(outRow, 9).Value = gross - fee
    outRow = outRow + 1
End Sub

Sub BuildRoundTrips()
    Dim wsD As Worksheet, wsT As Worksheet
    Dim lastRow As Long, lastCol As Long, r As Long, outRow As Long
    Dim cTime As Long, cSym As Long, cSide As Long, cQty As Long
    Dim cPnl As Long, cFee As Long, cId As Long
    Dim sym As String, curSym As String
    Dim t As Date, qty As Double, signedQty As Double, pnl As Double, fee As Double
    Dim netQty As Double, newQty As Double, closeShare As Double
    Dim rtSide As String, rtOpen As Date, rtPnl As Double, rtFee As Double, rtFills As Long
    Dim rawPnl As Double, rawFee As Double, tripPnl As Double, tripFee As Double
    Dim orphanRows As Long, orphanPnl As Double, orphanFee As Double
    Dim openPnl As Double, openFee As Double
    Dim months As New Collection, m As Variant, s As Variant
    Dim i As Long, lastTrip As Long, sumOut As Long
    Dim n As Long, w As Long, g As Double, f As Double
    Dim okPnl As Boolean, okFee As Boolean

    On Error GoTo Fail
    Set wsD = ThisWorkbook.Worksheets("Data")

    cTime = FindCol(wsD, "Time")
    cSym = FindCol(wsD, "Symbol")
    cSide = FindCol(wsD, "Side")
    cQty = FindCol(wsD, "Quantity")
    cPnl = FindCol(wsD, "Realized Profit")
    cId = FindCol(wsD, "Trade ID")
    cFee = FindCol(wsD, "FeeUSDT")
    lastRow = wsD.Cells(wsD.Rows.Count, cTime).End(xlUp).Row
    lastCol = wsD.Cells(1, wsD.Columns.Count).End(xlToLeft).Column
    
    ' 1) Sort Data: Symbol, then Time, then Trade ID (oldest first)
    wsD.Range(wsD.Cells(1, 1), wsD.Cells(lastRow, lastCol)).Sort _
        Key1:=wsD.Cells(1, cSym), Order1:=xlAscending, _
        Key2:=wsD.Cells(1, cTime), Order2:=xlAscending, _
        Key3:=wsD.Cells(1, cId), Order3:=xlAscending, Header:=xlYes
        
    ' 2) Prepare output sheet
    Set wsT = GetOrAddSheet("RoundTrips")
    wsT.Cells.Clear
    wsT.Range("A1:I1").Value = Array("Symbol", "Side", "Open Time", "Close Time", _
                                     "Close Month", "Fills", "Gross PnL", "Fees", "Net PnL")
    wsT.Range("A1:I1").Font.Bold = True
    outRow = 2
    curSym = ""
    netQty = 0
    

    ' 3) Walk through every trade row
    For r = 2 To lastRow
        sym = wsD.Cells(r, cSym).Value
        t = wsD.Cells(r, cTime).Value
        qty = wsD.Cells(r, cQty).Value
        pnl = wsD.Cells(r, cPnl).Value
        fee = wsD.Cells(r, cFee).Value
        If UCase(Trim(wsD.Cells(r, cSide).Value)) = "BUY" Then
            signedQty = qty
        Else
            signedQty = -qty
        End If
        rawPnl = rawPnl + pnl
        rawFee = rawFee + fee
        
        ' New symbol: anything still open on the previous symbol stays open
        If sym <> curSym Then
            If netQty <> 0 Then
                openPnl = openPnl + rtPnl
                openFee = openFee + rtFee
            End If
            curSym = sym
            netQty = 0
        End If
        If netQty = 0 Then
            If pnl <> 0 Then
                ' Closing a position opened before this file starts: cannot be matched
                orphanRows = orphanRows + 1
                orphanPnl = orphanPnl + pnl
                orphanFee = orphanFee + fee
                GoTo NextRow
            End If
            ' Start a new round trip
            If signedQty > 0 Then rtSide = "LONG" Else rtSide = "SHORT"
            rtOpen = t: rtPnl = 0: rtFee = 0: rtFills = 0
        End If
        newQty = Round(netQty + signedQty, 8)

        If newQty = 0 Then
            ' Fully closed: write the round trip
            rtPnl = rtPnl + pnl
            rtFee = rtFee + fee
            rtFills = rtFills + 1
            WriteTrip wsT, outRow, sym, rtSide, rtOpen, t, rtFills, rtPnl, rtFee
            tripPnl = tripPnl + rtPnl
            tripFee = tripFee + rtFee

        ElseIf netQty = 0 Or Sgn(newQty) = Sgn(netQty) Then
            ' Opening, adding, or partial close: keep accumulating
            rtPnl = rtPnl + pnl
            rtFee = rtFee + fee
            rtFills = rtFills + 1

        Else
            ' Flip: one order closes the old side and opens the opposite side
            closeShare = Abs(netQty) / qty
            rtPnl = rtPnl + pnl
            rtFee = rtFee + fee * closeShare
            rtFills = rtFills + 1
            WriteTrip wsT, outRow, sym, rtSide, rtOpen, t, rtFills, rtPnl, rtFee
            tripPnl = tripPnl + rtPnl
            tripFee = tripFee + rtFee

            If newQty > 0 Then rtSide = "LONG" Else rtSide = "SHORT"
            rtOpen = t
            rtPnl = 0
            rtFee = fee * (1 - closeShare)
            rtFills = 1
        End If

        netQty = newQty
NextRow:
    Next r

    ' Last symbol may still be open
    If netQty <> 0 Then
        openPnl = openPnl + rtPnl
        openFee = openFee + rtFee
    End If
    ' 4) Summary by close month x side (win = net PnL > 0)
    lastTrip = outRow - 1
    On Error Resume Next
    For i = 2 To lastTrip
        months.Add wsT.Cells(i, 5).Value, CStr(wsT.Cells(i, 5).Value)
    Next i
    On Error GoTo Fail

    wsT.Range("K1:R1").Value = Array("Close Month", "Side", "Trips", "Wins", _
                                     "Win Rate", "Gross PnL", "Fees", "Net PnL")
    wsT.Range("K1:R1").Font.Bold = True
    sumOut = 2
    For Each m In months
        For Each s In Array("LONG", "SHORT")
            n = 0: w = 0: g = 0: f = 0
            For i = 2 To lastTrip
                If wsT.Cells(i, 5).Value = m And wsT.Cells(i, 2).Value = s Then
                    n = n + 1
                    If wsT.Cells(i, 9).Value > 0 Then w = w + 1
                    g = g + wsT.Cells(i, 7).Value
                    f = f + wsT.Cells(i, 8).Value
                End If
            Next i
            wsT.Cells(sumOut, "K").NumberFormat = "@"
            wsT.Cells(sumOut, "K").Value = m
            wsT.Cells(sumOut, "L").Value = s
            wsT.Cells(sumOut, "M").Value = n
            wsT.Cells(sumOut, "N").Value = w
            If n > 0 Then wsT.Cells(sumOut, "O").Value = w / n Else wsT.Cells(sumOut, "O").Value = 0
            wsT.Cells(sumOut, "P").Value = g
            wsT.Cells(sumOut, "Q").Value = f
            wsT.Cells(sumOut, "R").Value = g - f
            sumOut = sumOut + 1
        Next s
    Next m

    If sumOut > 3 Then
        wsT.Range("K1:R" & sumOut - 1).Sort _
            Key1:=wsT.Range("K1"), Order1:=xlAscending, _
            Key2:=wsT.Range("L1"), Order2:=xlAscending, Header:=xlYes
    End If
    ' 5) Formats
    wsT.Range("C2:D" & lastTrip).NumberFormat = "yyyy-mm-dd hh:mm"
    wsT.Range("G2:I" & lastTrip).NumberFormat = "#,##0.0000"
    wsT.Range("O2:O" & sumOut).NumberFormat = "0.0%"
    wsT.Range("P2:R" & sumOut).NumberFormat = "#,##0.00"
    wsT.Columns("A:R").AutoFit

    ' 6) Self-check: trips + orphans + still-open = raw totals
    okPnl = Abs((tripPnl + orphanPnl + openPnl) - rawPnl) < 0.000001
    okFee = Abs((tripFee + orphanFee + openFee) - rawFee) < 0.000001

    MsgBox "Round trips: " & (lastTrip - 1) & vbNewLine & _
           "Orphan rows (opened before file start): " & orphanRows & vbNewLine & _
           "Still open at end: PnL " & Format(openPnl, "0.00") & ", Fee " & Format(openFee, "0.00") & vbNewLine & _
           "PnL check: " & IIf(okPnl, "OK", "MISMATCH") & vbNewLine & _
           "Fee check: " & IIf(okFee, "OK", "MISMATCH")
    Exit Sub

Fail:
    MsgBox "Round trip error: " & Err.Description, vbCritical
End Sub

Sub RunAll()
    If Not ImportCSV() Then Exit Sub
    CleanData
    BuildSummary
    BuildChart
    BuildRoundTrips
    ThisWorkbook.Worksheets("Report").Activate
End Sub
