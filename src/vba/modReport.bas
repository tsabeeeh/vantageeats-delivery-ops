Attribute VB_Name = "modReport"
Option Explicit

' ===========================================================================
'  modReport - writes the four reporting sheets.
'  The sheets carry the formatting; this module owns the numbers. Each writer
'  clears the block it owns and fills it again, so a refresh never leaves a
'  stale row behind.
' ===========================================================================

Private Const SHEET_SUMMARY As String = "11_Summary"
Private Const SHEET_EXCEPTIONS As String = "12_Exceptions"
Private Const SHEET_RECON As String = "13_Reconciliation"
Private Const SHEET_MANAGER As String = "14_ManagerReport"

' --- summary --------------------------------------------------------------

Public Sub WriteSummary()
    Dim ws As Worksheet
    Dim r As Long
    Dim i As Long
    Dim j As Long
    Dim c As Long
    Dim total As Long
    Dim order() As Long

    Set ws = SheetByName(SHEET_SUMMARY)
    ' clear only the value blocks: the section bars and column headers are part
    ' of the sheet layout and must survive a rebuild
    ClearRange ws, 5, 2, 24, 2
    ClearRange ws, 29, 1, 38, 9
    ClearRange ws, 43, 1, 66, 3
    ClearRange ws, 71, 2, 77, 25

    ws.Range("A3").Value = "Rebuilt " & Format$(Now, "yyyy-mm-dd hh:nn") & " by modReport.WriteSummary"
    ws.Range("A3").Font.Italic = True

    ' headline block, same order as the sheet template
    r = 5
    PutKpi ws, r, "Orders placed", KpiOrders, "#,##0"
    PutKpi ws, r, "Orders delivered", KpiDelivered, "#,##0"
    PutKpi ws, r, "Orders cancelled", KpiCancelled, "#,##0"
    PutKpi ws, r, "Cancellation rate", Pct(KpiCancelled, KpiOrders), "0.0""%"""
    PutKpi ws, r, "GMV (USD)", KpiGmvUsd, "#,##0"
    PutKpi ws, r, "Average order value (USD)", SafeDiv(KpiGmvUsd, KpiDelivered), "#,##0.00"
    PutKpi ws, r, "Commission revenue (USD)", KpiCommissionUsd, "#,##0"
    PutKpi ws, r, "Delivery fee revenue (USD)", KpiFeeUsd, "#,##0"
    PutKpi ws, r, "Promotions given (USD)", KpiPromoUsd, "#,##0"
    PutKpi ws, r, "Refunds settled (USD)", RcRefundsSettled, "#,##0"
    PutKpi ws, r, "Net revenue (USD)", KpiCommissionUsd + KpiFeeUsd - KpiPromoUsd - RcRefundsSettled, "#,##0"
    PutKpi ws, r, "Rider payouts (USD)", RcPayoutsPaid, "#,##0"
    PutKpi ws, r, "Contribution after rider cost (USD)", _
           KpiCommissionUsd + KpiFeeUsd - KpiPromoUsd - RcRefundsSettled - RcPayoutsPaid, "#,##0"
    PutKpi ws, r, "On-time deliveries", Pct(KpiOnTime, KpiDelivered), "0.0""%"""
    PutKpi ws, r, "Late deliveries", KpiLate, "#,##0"
    PutKpi ws, r, "Service credit exposure on late orders (USD)", KpiLateCreditUsd, "#,##0"
    PutKpi ws, r, "Average delivery time (minutes)", SafeDiv(KpiMinuteSum, KpiDelivered), "#,##0.0"
    PutKpi ws, r, "90th percentile delivery time (minutes)", KpiP90, "#,##0.0"
    PutKpi ws, r, "Active customers", KpiCustomers, "#,##0"
    PutKpi ws, r, "Promotion usage (% of orders)", Pct(KpiPromoOrders, KpiOrders), "0.0""%"""

    ' by market, largest GMV first
    r = 29
    order = CitiesByGmv()
    For i = 0 To CityCount - 1
        c = order(i)
        ws.Cells(r, 1).Value = CountryOfCity(c)
        ws.Cells(r, 2).Value = CityName(c)
        ws.Cells(r, 3).Value = CityOrders(c)
        ws.Cells(r, 4).Value = CityDeliv(c)
        ws.Cells(r, 5).Value = Pct(CityCancel(c), CityOrders(c))
        ws.Cells(r, 6).Value = CityGmvUsd(c)
        ws.Cells(r, 7).Value = SafeDiv(CityGmvUsd(c), CityDeliv(c))
        ws.Cells(r, 8).Value = Pct(CityOnTime(c), CityDeliv(c))
        ws.Cells(r, 9).Value = SafeDiv(CityMinSum(c), CityDeliv(c))
        ws.Cells(r, 3).NumberFormat = "#,##0"
        ws.Cells(r, 4).NumberFormat = "#,##0"
        ws.Cells(r, 5).NumberFormat = "0.0""%"""
        ws.Cells(r, 6).NumberFormat = "#,##0"
        ws.Cells(r, 7).NumberFormat = "#,##0.00"
        ws.Cells(r, 8).NumberFormat = "0.0""%"""
        ws.Cells(r, 9).NumberFormat = "#,##0.0"
        r = r + 1
    Next i

    ' orders by hour
    total = 0
    For i = 0 To 23
        total = total + HourOrders(i)
    Next i
    r = 43
    For i = 0 To 23
        ws.Cells(r, 1).Value = Format$(i, "00") & ":00"
        ws.Cells(r, 2).Value = HourOrders(i)
        ws.Cells(r, 3).Value = SafeDiv(HourOrders(i), total)
        ws.Cells(r, 2).NumberFormat = "#,##0"
        ' the cell holds a fraction, so a real percent format is needed here
        ws.Cells(r, 3).NumberFormat = "0.0%"
        r = r + 1
    Next i

    ' day of week x hour
    For i = 0 To 6
        For j = 0 To 23
            ws.Cells(71 + i, 2 + j).Value = DowHour(i, j)
            ws.Cells(71 + i, 2 + j).NumberFormat = "#,##0"
        Next j
    Next i
End Sub

Private Sub PutKpi(ByVal ws As Worksheet, ByRef r As Long, ByVal caption As String, _
                   ByVal metricValue As Double, ByVal fmt As String)
    ws.Cells(r, 1).Value = caption
    ws.Cells(r, 2).Value = metricValue
    ws.Cells(r, 2).NumberFormat = fmt
    r = r + 1
End Sub

Private Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    If b = 0 Then
        SafeDiv = 0
    Else
        SafeDiv = a / b
    End If
End Function

Private Function Pct(ByVal a As Double, ByVal b As Double) As Double
    Pct = SafeDiv(a, b) * 100
End Function

Private Function CitiesByGmv() As Long()
    Dim idx() As Long
    Dim i As Long
    Dim j As Long
    Dim tmp As Long

    ReDim idx(0 To MaxLong3(CityCount, 1) - 1)
    For i = 0 To CityCount - 1
        idx(i) = i
    Next i
    For i = 1 To CityCount - 1
        tmp = idx(i)
        j = i - 1
        Do While j >= 0
            If CityGmvUsd(idx(j)) >= CityGmvUsd(tmp) Then Exit Do
            idx(j + 1) = idx(j)
            j = j - 1
        Loop
        idx(j + 1) = tmp
    Next i
    CitiesByGmv = idx
End Function

Private Function MaxLong3(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLong3 = a Else MaxLong3 = b
End Function

' --- exceptions -----------------------------------------------------------

Public Sub WriteExceptions()
    Dim ws As Worksheet
    Dim r As Long
    Dim i As Long
    Dim cats As Variant
    Dim total As Double

    Set ws = SheetByName(SHEET_EXCEPTIONS)
    ClearRange ws, 6, 1, 13, 3
    If LastRowOf(ws) >= 18 Then
        ClearRange ws, 18, 1, LastRowOf(ws), 8
    End If

    cats = Array("SLA breach by zone", "Late delivery by restaurant", "Cancellation pattern", _
                 "Refund abuse", "Promotion abuse", "Rider under-utilisation", "Rider cherry-picking")

    r = 6
    For i = LBound(cats) To UBound(cats)
        ws.Cells(r, 1).Value = cats(i)
        ws.Cells(r, 2).Value = ExcCountByCategory(CStr(cats(i)))
        ws.Cells(r, 3).Value = ExcMoneyByCategory(CStr(cats(i)))
        ws.Cells(r, 2).NumberFormat = "#,##0"
        ws.Cells(r, 3).NumberFormat = "#,##0"
        total = total + ExcMoneyByCategory(CStr(cats(i)))
        r = r + 1
    Next i
    ws.Cells(r, 1).Value = "Total"
    ws.Cells(r, 3).Value = total
    ws.Cells(r, 3).NumberFormat = "#,##0"

    r = 18
    For i = 0 To ExcCount - 1
        ws.Cells(r, 1).Value = Exc(i).Category
        ws.Cells(r, 2).Value = Exc(i).Market
        ws.Cells(r, 3).Value = Exc(i).Entity
        ws.Cells(r, 4).Value = Exc(i).Metric
        ws.Cells(r, 5).Value = Exc(i).Value
        ws.Cells(r, 6).Value = Exc(i).Count
        ws.Cells(r, 7).Value = Exc(i).MoneyUsd
        ws.Cells(r, 8).Value = Exc(i).Action
        ws.Cells(r, 5).NumberFormat = "#,##0.0"
        ws.Cells(r, 6).NumberFormat = "#,##0"
        ws.Cells(r, 7).NumberFormat = "#,##0"
        r = r + 1
    Next i

    ws.Range("A18:H" & (17 + MaxLong3(ExcCount, 1))).Borders.LineStyle = xlContinuous
End Sub

' --- reconciliation -------------------------------------------------------

Public Sub WriteReconciliation()
    Dim ws As Worksheet

    Set ws = SheetByName(SHEET_RECON)
    ClearRange ws, 6, 1, 10, 4
    ClearRange ws, 14, 1, 21, 2

    ws.Cells(6, 1).Value = "Order value, non-cancelled orders"
    ws.Cells(6, 2).Value = RcOrdersValue
    ws.Cells(6, 3).Value = RcOrdersValue
    ws.Cells(6, 4).Value = 0

    ws.Cells(7, 1).Value = "Payments settled"
    ws.Cells(7, 2).Value = RcOrdersValue
    ws.Cells(7, 3).Value = RcPaymentsSettled
    ws.Cells(7, 4).Value = RcPaymentsSettled - RcOrdersValue

    ws.Cells(8, 1).Value = "Refunds settled"
    ws.Cells(8, 2).Value = RcRefundsSettled
    ws.Cells(8, 3).Value = RcRefundsSettled
    ws.Cells(8, 4).Value = 0

    ws.Cells(9, 1).Value = "Refunds approved but not deducted"
    ws.Cells(9, 2).Value = 0
    ws.Cells(9, 3).Value = RcRefundsPending
    ws.Cells(9, 4).Value = RcRefundsPending

    ws.Cells(10, 1).Value = "Rider payouts paid"
    ws.Cells(10, 2).Value = RcExpectedRiderCost
    ws.Cells(10, 3).Value = RcPayoutsPaid
    ws.Cells(10, 4).Value = RcPayoutVariance

    ws.Range("B6:D10").NumberFormat = "#,##0.00"

    ' the difference, explained
    ws.Cells(14, 1).Value = "Cash collected by riders, never remitted"
    ws.Cells(14, 2).Value = -RcUnremitted
    ws.Cells(15, 1).Value = "Duplicate payment captures"
    ws.Cells(15, 2).Value = RcDuplicatePayments
    ws.Cells(16, 1).Value = "Refunds approved but not deducted"
    ws.Cells(16, 2).Value = RcRefundsPending
    ws.Cells(17, 1).Value = "Payout variance against the contract"
    ws.Cells(17, 2).Value = -RcPayoutVariance

    ws.Cells(18, 1).Value = "Total explained"
    ws.Cells(18, 2).Value = RcExplained
    ws.Cells(19, 1).Value = "Difference in the settlement"
    ws.Cells(19, 2).Value = RcDifference
    ws.Cells(20, 1).Value = "Unexplained residual"
    ws.Cells(20, 2).Value = RcUnexplained

    ws.Range("B14:B20").NumberFormat = "#,##0.00"

    If Abs(RcUnexplained) <= Cfg.ReconTolerance Then
        ws.Cells(21, 2).Value = "Fully explained within tolerance (" & Format$(Cfg.ReconTolerance, "0.00") & " " & Cfg.ReportingCcy & ")"
    Else
        ws.Cells(21, 2).Value = "Not explained: investigate before closing the period"
    End If
End Sub

' --- manager report -------------------------------------------------------

Public Sub WriteManagerReport()
    Dim ws As Worksheet
    Dim i As Long
    Dim r As Long

    Set ws = SheetByName(SHEET_MANAGER)
    ClearRange ws, 5, 2, 5, 2
    ClearRange ws, 5, 5, 5, 5
    ClearRange ws, 7, 2, 7, 2
    ClearRange ws, 7, 5, 7, 5
    ClearRange ws, 9, 2, 9, 2
    ClearRange ws, 9, 5, 9, 5
    ClearRange ws, 13, 2, 17, 6
    ClearRange ws, 25, 3, 25, 3

    ws.Range("B5").Value = Format$(KpiDelivered, "#,##0")
    ws.Range("E5").Value = "$" & Format$(RoundTo(KpiGmvUsd, 0), "#,##0")
    ws.Range("B7").Value = Format$(Pct(KpiOnTime, KpiDelivered), "0.0") & "%"
    ws.Range("E7").Value = Format$(SafeDiv(KpiMinuteSum, KpiDelivered), "0.0") & " min"
    ws.Range("B9").Value = Format$(Pct(KpiCancelled, KpiOrders), "0.0") & "%"
    ws.Range("E9").Value = "$" & Format$(RoundTo(KpiCommissionUsd + KpiFeeUsd - KpiPromoUsd - _
                                                RcRefundsSettled - RcPayoutsPaid, 0), "#,##0")

    r = 13
    For i = 0 To 4
        If i < ExcCount Then
            ws.Cells(r, 2).Value = Exc(i).Entity
            ws.Cells(r, 3).Value = Exc(i).MoneyUsd
            ws.Cells(r, 3).NumberFormat = "#,##0"
            ws.Cells(r, 5).Value = Exc(i).Evidence
            ws.Cells(r, 6).Value = Exc(i).Action
        End If
        r = r + 1
    Next i

    ws.Cells(25, 3).Value = "A difference of " & Format$(RcDifference, "#,##0.00") & " USD was found between " & _
        "orders, payments, refunds and rider payouts; " & Format$(RcExplained, "#,##0.00") & _
        " of it is explained by unremitted cash, duplicate captures, approved-but-undeducted refunds " & _
        "and payout variance, leaving " & Format$(RcUnexplained, "#,##0.00") & " unexplained."
End Sub

' --- exception export -----------------------------------------------------

Public Function ExportExceptionCsv() As String
    Dim path As String
    Dim f As Integer
    Dim i As Long
    Dim folder As String

    folder = ThisWorkbook.Path
    If Len(folder) = 0 Then folder = Environ$("TEMP")
    path = folder & Application.PathSeparator & "exception_report_" & _
           Format$(Now, "yyyymmdd_hhnn") & ".csv"

    f = FreeFile
    Open path For Output As #f
    Print #f, "category,market,entity,metric,value,orders,money_at_stake_usd,evidence,action"
    For i = 0 To ExcCount - 1
        Print #f, CsvField(Exc(i).Category) & "," & CsvField(Exc(i).Market) & "," & _
                   CsvField(Exc(i).Entity) & "," & CsvField(Exc(i).Metric) & "," & _
                   Format$(Exc(i).Value, "0.0") & "," & CStr(Exc(i).Count) & "," & _
                   Format$(Exc(i).MoneyUsd, "0.00") & "," & CsvField(Exc(i).Evidence) & "," & _
                   CsvField(Exc(i).Action)
    Next i
    Close #f

    ExportExceptionCsv = path
End Function

Private Function CsvField(ByVal s As String) As String
    s = Replace(s, """", """""")
    CsvField = """" & s & """"
End Function
