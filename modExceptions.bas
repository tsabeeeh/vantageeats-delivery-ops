Attribute VB_Name = "modExceptions"
Option Explicit

' ===========================================================================
'  modExceptions - one pass over the orders, then the exception rules.
'  Every rule reads its threshold from Cfg (02_Settings) and sizes the money
'  at stake in the reporting currency.
' ===========================================================================

Public Type ExcRow
    Category As String
    Market As String
    Entity As String
    Metric As String
    Value As Double
    Count As Long
    MoneyUsd As Double
    Evidence As String
    Action As String
End Type

Public Exc() As ExcRow
Public ExcCount As Long

' --- aggregates -----------------------------------------------------------

Public KpiOrders As Long
Public KpiDelivered As Long
Public KpiCancelled As Long
Public KpiFailed As Long
Public KpiGmvUsd As Double
Public KpiCommissionUsd As Double
Public KpiFeeUsd As Double
Public KpiPromoUsd As Double
Public KpiOnTime As Long
Public KpiLate As Long
Public KpiMinuteSum As Double
Public KpiLateCreditUsd As Double
Public KpiP90 As Double
Public KpiPromoOrders As Long
Public KpiCustomers As Long

Public ZoneDeliv() As Long
Public ZoneLate() As Long
Public ZoneMinSum() As Double
Public ZoneValueUsd() As Double

Public RestOrders() As Long
Public RestDeliv() As Long
Public RestCancel() As Long
Public RestLatePrep() As Long
Public RestPrepSum() As Double
Public RestValueUsd() As Double
Public RestCancelValueUsd() As Double

Public CityOrders() As Long
Public CityDeliv() As Long
Public CityCancel() As Long
Public CityGmvUsd() As Double
Public CityOnTime() As Long
Public CityLate() As Long
Public CityMinSum() As Double
Public CityPromoUsd() As Double

Public CustPromoOrders() As Long
Public CustPromoUsd() As Double
Public CustFirstUses() As Long
Public CustFirstUsd() As Double
Public CustRefunds() As Long
Public CustRefundUsd() As Double

Public RiderDeliv() As Long
Public RiderLegSum() As Double
Public RiderLegCount() As Long
Public RiderWeekBits() As Long

Public HourOrders(0 To 23) As Long
Public DowHour(0 To 6, 0 To 23) As Long

Private MinuteBuf() As Double

Public Sub BuildAggregates()
    Dim i As Long
    Dim ctry As Long
    Dim valueLocal As Double
    Dim valueUsd As Double
    Dim mins As Double
    Dim prep As Double
    Dim wk As Long
    Dim dow As Long
    Dim hr As Long

    ReDim ZoneDeliv(0 To MaxLong(ZoneCount, 1) - 1)
    ReDim ZoneLate(0 To MaxLong(ZoneCount, 1) - 1)
    ReDim ZoneMinSum(0 To MaxLong(ZoneCount, 1) - 1)
    ReDim ZoneValueUsd(0 To MaxLong(ZoneCount, 1) - 1)

    ReDim RestOrders(0 To MaxLong(RestCount, 1) - 1)
    ReDim RestDeliv(0 To MaxLong(RestCount, 1) - 1)
    ReDim RestCancel(0 To MaxLong(RestCount, 1) - 1)
    ReDim RestLatePrep(0 To MaxLong(RestCount, 1) - 1)
    ReDim RestPrepSum(0 To MaxLong(RestCount, 1) - 1)
    ReDim RestValueUsd(0 To MaxLong(RestCount, 1) - 1)
    ReDim RestCancelValueUsd(0 To MaxLong(RestCount, 1) - 1)

    ReDim CityOrders(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityDeliv(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityCancel(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityGmvUsd(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityOnTime(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityLate(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityMinSum(0 To MaxLong(CityCount, 1) - 1)
    ReDim CityPromoUsd(0 To MaxLong(CityCount, 1) - 1)

    ReDim CustPromoOrders(0 To MaxLong(CustCount, 1) - 1)
    ReDim CustPromoUsd(0 To MaxLong(CustCount, 1) - 1)
    ReDim CustFirstUses(0 To MaxLong(CustCount, 1) - 1)
    ReDim CustFirstUsd(0 To MaxLong(CustCount, 1) - 1)
    ReDim CustRefunds(0 To MaxLong(CustCount, 1) - 1)
    ReDim CustRefundUsd(0 To MaxLong(CustCount, 1) - 1)

    ReDim RiderDeliv(0 To MaxLong(RiderCount, 1) - 1)
    ReDim RiderLegSum(0 To MaxLong(RiderCount, 1) - 1)
    ReDim RiderLegCount(0 To MaxLong(RiderCount, 1) - 1)
    ReDim RiderWeekBits(0 To MaxLong(RiderCount, 1) - 1)

    If OrderCount = 0 Then Exit Sub
    ReDim MinuteBuf(0 To OrderCount - 1)

    KpiOrders = OrderCount
    For i = 0 To OrderCount - 1
        With Orders(i)
            ctry = CountryOfCityIdx(.CityIdx)
            valueLocal = .Basket + .Fee - .Promo
            valueUsd = UsdOf(valueLocal, ctry)

            If .CityIdx >= 0 Then CityOrders(.CityIdx) = CityOrders(.CityIdx) + 1
            If .RestIdx >= 0 Then RestOrders(.RestIdx) = RestOrders(.RestIdx) + 1
            If .Promo > 0 Then KpiPromoOrders = KpiPromoOrders + 1
            If .Created > 0 Then
                hr = Hour(.Created)
                dow = Weekday(.Created, vbMonday) - 1
                HourOrders(hr) = HourOrders(hr) + 1
                DowHour(dow, hr) = DowHour(dow, hr) + 1
            End If

            If .Promo > 0 And .CustIdx >= 0 Then
                CustPromoOrders(.CustIdx) = CustPromoOrders(.CustIdx) + 1
                CustPromoUsd(.CustIdx) = CustPromoUsd(.CustIdx) + UsdOf(.Promo, ctry)
                If .FirstOrderPromo Then
                    CustFirstUses(.CustIdx) = CustFirstUses(.CustIdx) + 1
                    CustFirstUsd(.CustIdx) = CustFirstUsd(.CustIdx) + UsdOf(.Promo, ctry)
                End If
            End If

            If .Status = 2 Then
                KpiCancelled = KpiCancelled + 1
                If .CityIdx >= 0 Then CityCancel(.CityIdx) = CityCancel(.CityIdx) + 1
                If .RestIdx >= 0 Then
                    RestCancel(.RestIdx) = RestCancel(.RestIdx) + 1
                    RestCancelValueUsd(.RestIdx) = RestCancelValueUsd(.RestIdx) + valueUsd
                End If
            Else
                If .Status = 3 Then KpiFailed = KpiFailed + 1
                KpiDelivered = KpiDelivered + 1

                KpiGmvUsd = KpiGmvUsd + valueUsd
                KpiFeeUsd = KpiFeeUsd + UsdOf(.Fee, ctry)
                KpiPromoUsd = KpiPromoUsd + UsdOf(.Promo, ctry)
                If .RestIdx >= 0 Then
                    KpiCommissionUsd = KpiCommissionUsd + UsdOf(.Basket * Rests(.RestIdx).Commission, ctry)
                    RestDeliv(.RestIdx) = RestDeliv(.RestIdx) + 1
                    RestValueUsd(.RestIdx) = RestValueUsd(.RestIdx) + valueUsd
                End If
                If .CityIdx >= 0 Then
                    CityDeliv(.CityIdx) = CityDeliv(.CityIdx) + 1
                    CityGmvUsd(.CityIdx) = CityGmvUsd(.CityIdx) + valueUsd
                    CityPromoUsd(.CityIdx) = CityPromoUsd(.CityIdx) + UsdOf(.Promo, ctry)
                End If
                If .ZoneIdx >= 0 Then
                    ZoneDeliv(.ZoneIdx) = ZoneDeliv(.ZoneIdx) + 1
                    ZoneValueUsd(.ZoneIdx) = ZoneValueUsd(.ZoneIdx) + valueUsd
                End If

                If .Delivered > 0 And .Created > 0 Then
                    mins = MinutesBetween(.Created, .Delivered)
                    If mins >= 0 Then
                        MinuteBuf(KpiOnTime + KpiLate) = mins
                        KpiMinuteSum = KpiMinuteSum + mins
                        If .ZoneIdx >= 0 Then ZoneMinSum(.ZoneIdx) = ZoneMinSum(.ZoneIdx) + mins
                        If .CityIdx >= 0 Then CityMinSum(.CityIdx) = CityMinSum(.CityIdx) + mins

                        If .ZoneIdx >= 0 Then
                            If mins <= Zones(.ZoneIdx).Sla + Cfg.SlaBuffer Then
                                KpiOnTime = KpiOnTime + 1
                                If .CityIdx >= 0 Then CityOnTime(.CityIdx) = CityOnTime(.CityIdx) + 1
                            Else
                                KpiLate = KpiLate + 1
                                ZoneLate(.ZoneIdx) = ZoneLate(.ZoneIdx) + 1
                                KpiLateCreditUsd = KpiLateCreditUsd + valueUsd * Cfg.SlaCreditPct / 100
                                If .CityIdx >= 0 Then CityLate(.CityIdx) = CityLate(.CityIdx) + 1
                            End If
                        End If
                    End If
                End If

                If .PickedUp > 0 And .Dispatched > 0 Then
                    prep = MinutesBetween(.Dispatched, .PickedUp)
                    If prep >= 0 And .RestIdx >= 0 Then
                        RestPrepSum(.RestIdx) = RestPrepSum(.RestIdx) + prep
                        If prep > Cfg.RestPrepLateMin Then
                            RestLatePrep(.RestIdx) = RestLatePrep(.RestIdx) + 1
                        End If
                    End If
                End If

                If .RiderIdx >= 0 Then
                    RiderDeliv(.RiderIdx) = RiderDeliv(.RiderIdx) + 1
                    If .PickedUp > 0 And .Delivered > 0 Then
                        RiderLegSum(.RiderIdx) = RiderLegSum(.RiderIdx) + MinutesBetween(.PickedUp, .Delivered)
                        RiderLegCount(.RiderIdx) = RiderLegCount(.RiderIdx) + 1
                    End If
                    wk = WeekIndexOf(.Created)
                    If wk >= 0 And wk <= 31 Then
                        RiderWeekBits(.RiderIdx) = RiderWeekBits(.RiderIdx) Or BitValue(wk)
                    End If
                End If
            End If
        End With
    Next i

    KpiP90 = Percentile90(MinuteBuf, KpiOnTime + KpiLate)
    KpiCustomers = CountActiveCustomers
End Sub

Private Function MaxLong(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLong = a Else MaxLong = b
End Function

Public Function BitValue(ByVal position As Long) As Long
    Dim v As Long
    v = 1
    If position <= 0 Then
        BitValue = 1
        Exit Function
    End If
    If position > 30 Then position = 30
    BitValue = 2 ^ position
End Function

Public Function CountBits(ByVal mask As Long) As Long
    Dim n As Long
    Do While mask > 0
        If (mask And 1) = 1 Then n = n + 1
        mask = Int(mask / 2)
    Loop
    CountBits = n
End Function

Private Function Percentile90(ByRef values() As Double, ByVal n As Long) As Double
    Dim copy() As Double
    Dim i As Long
    Dim j As Long
    Dim gap As Long
    Dim tmp As Double

    If n = 0 Then Exit Function
    ReDim copy(0 To n - 1)
    For i = 0 To n - 1
        copy(i) = values(i)
    Next i

    gap = n \ 2
    Do While gap > 0
        For i = gap To n - 1
            tmp = copy(i)
            j = i
            Do While j >= gap
                If copy(j - gap) <= tmp Then Exit Do
                copy(j) = copy(j - gap)
                j = j - gap
            Loop
            copy(j) = tmp
        Next i
        gap = gap \ 2
    Loop

    Percentile90 = copy(Int(n * 0.9))
End Function

Private Function CountActiveCustomers() As Long
    Dim i As Long
    Dim seen As Long

    ' customers are addressed by index, so a boolean array counts them exactly
    If CustCount = 0 Then Exit Function
    Dim flags() As Boolean
    ReDim flags(0 To CustCount - 1)
    For i = 0 To OrderCount - 1
        If Orders(i).CustIdx >= 0 Then flags(Orders(i).CustIdx) = True
    Next i
    For i = 0 To CustCount - 1
        If flags(i) Then seen = seen + 1
    Next i
    CountActiveCustomers = seen
End Function

' --- exception detection --------------------------------------------------

Public Sub AddExc(ByVal category As String, ByVal market As String, ByVal entity As String, _
                  ByVal metric As String, ByVal metricValue As Double, ByVal count As Long, _
                  ByVal moneyUsd As Double, ByVal evidence As String, ByVal action As String)
    ReDim Preserve Exc(0 To ExcCount)
    With Exc(ExcCount)
        .Category = category
        .Market = market
        .Entity = entity
        .Metric = metric
        .Value = metricValue
        .Count = count
        .MoneyUsd = moneyUsd
        .Evidence = evidence
        .Action = action
    End With
    ExcCount = ExcCount + 1
End Sub

Public Sub DetectExceptions()
    Dim i As Long
    Dim rate As Double
    Dim avg As Double
    Dim money As Double
    Dim weeks As Long
    Dim perWeek As Double
    Dim cityAvg As Double
    Dim cityMedian As Double
    Dim deliveries As Double
    Dim lost As Double
    Dim j As Long

    ExcCount = 0
    Erase Exc

    ' 1. SLA breaches by zone
    For i = 0 To ZoneCount - 1
        If ZoneDeliv(i) >= Cfg.MinOrders Then
            rate = ZoneLate(i) / ZoneDeliv(i) * 100
            If rate >= Cfg.SlaBreachPct Then
                avg = ZoneValueUsd(i) / ZoneDeliv(i)
                money = ZoneLate(i) * avg * Cfg.SlaCreditPct / 100
                AddExc "SLA breach by zone", MarketLabel(Zones(i).CityIdx), Zones(i).Name, _
                       "Late deliveries %", rate, ZoneLate(i), money, _
                       CStr(ZoneLate(i)) & " of " & CStr(ZoneDeliv(i)) & " deliveries late against a " & _
                       Format$(Zones(i).Sla, "0") & " minute promise; average " & _
                       Format$(ZoneMinSum(i) / ZoneDeliv(i), "0.0") & " minutes", _
                       "Re-cut the promise or move courier capacity into the zone"
            End If
        End If
    Next i

    ' 2. Late deliveries by restaurant (kitchen time, not courier time)
    For i = 0 To RestCount - 1
        If RestDeliv(i) >= Cfg.MinOrders Then
            rate = RestLatePrep(i) / RestDeliv(i) * 100
            If rate >= Cfg.RestLatePct Then
                avg = RestValueUsd(i) / RestDeliv(i)
                money = RestLatePrep(i) * avg * Cfg.SlaCreditPct / 100
                AddExc "Late delivery by restaurant", MarketLabel(Rests(i).CityIdx), Rests(i).Name, _
                       "Late preparation %", rate, RestLatePrep(i), money, _
                       "average preparation " & Format$(RestPrepSum(i) / RestDeliv(i), "0.0") & _
                       " minutes; " & CStr(RestLatePrep(i)) & " of " & CStr(RestDeliv(i)) & _
                       " orders over the limit", _
                       "Contract review: kitchen capacity and preparation SLA"
            End If
        End If
    Next i

    ' 3. Cancellation patterns
    For i = 0 To RestCount - 1
        If RestOrders(i) >= Cfg.MinOrders Then
            rate = RestCancel(i) / RestOrders(i) * 100
            If rate >= Cfg.CancelPct Then
                AddExc "Cancellation pattern", MarketLabel(Rests(i).CityIdx), Rests(i).Name, _
                       "Cancellation %", rate, RestCancel(i), RestCancelValueUsd(i), _
                       CStr(RestCancel(i)) & " cancellations in " & CStr(RestOrders(i)) & _
                       " orders; lost order value", _
                       "Menu availability check and stock sync"
            End If
        End If
    Next i

    ' 4. Refund abuse
    For i = 0 To CustCount - 1
        If CustRefunds(i) >= Cfg.RefundMinCount And CustRefundUsd(i) >= Cfg.RefundMinUsd Then
            AddExc "Refund abuse", MarketLabel(CustCityIdx(i)), CustIds(i), "Refunds", _
                   CustRefunds(i), CustRefunds(i), CustRefundUsd(i), _
                   CStr(CustRefunds(i)) & " refunds worth " & Format$(CustRefundUsd(i), "#,##0.00") & _
                   " USD in the period", _
                   "Manual review before the next payout run"
        End If
    Next i

    ' 5. Promotion abuse - a first-order code is meant to be used once
    For i = 0 To CustCount - 1
        If CustFirstUses(i) >= Cfg.PromoRepeatUses Then
            AddExc "Promotion abuse", MarketLabel(CustCityIdx(i)), CustIds(i), "Repeat first-order codes", _
                   CustFirstUses(i), CustFirstUses(i), CustFirstUsd(i), _
                   CStr(CustFirstUses(i)) & " uses of a first-order code, " & _
                   Format$(CustFirstUsd(i), "#,##0.00") & " USD of discount", _
                   "Block the code after the first redemption"
        End If
    Next i

    ' 6 and 7. Rider utilisation, measured against the rider's own city
    For i = 0 To CityCount - 1
        cityAvg = CityAverageLeg(i)
        cityMedian = CityMedianDeliveries(i)
        If cityAvg > 0 Then
            For j = 0 To RiderCount - 1
                If Riders(j).CityIdx = i Then
                    weeks = CountBits(RiderWeekBits(j))
                    If weeks < 1 Then weeks = 1
                    perWeek = RiderDeliv(j) / weeks
                    If perWeek < Cfg.RiderMinPerWeek Then
                        money = UsdOf((Cfg.RiderMinPerWeek - perWeek) * weeks * _
                                      Riders(j).PerDrop * 0.35, CountryOfCityIdx(i))
                        AddExc "Rider under-utilisation", MarketLabel(i), Riders(j).Id, _
                               "Deliveries per week", perWeek, RiderDeliv(j), money, _
                               Format$(perWeek, "0.0") & " deliveries per active week across " & _
                               CStr(weeks) & " weeks", _
                               "Re-plan shifts to match the demand curve"
                    End If

                    If RiderLegCount(j) > 0 Then
                        deliveries = RiderLegSum(j) / RiderLegCount(j)
                        If deliveries <= cityAvg * (1 + Cfg.RiderFastVarPct / 100) Then
                            If RiderDeliv(j) < cityMedian * Cfg.RiderCherryPct / 100 Then
                                lost = cityMedian - RiderDeliv(j)
                                If lost < 0 Then lost = 0
                                money = UsdOf(lost * Riders(j).PerDrop * 0.25, CountryOfCityIdx(i))
                                AddExc "Rider cherry-picking", MarketLabel(i), Riders(j).Id, _
                                       "Avg delivery leg (min)", deliveries, RiderDeliv(j), money, _
                                       Format$(deliveries, "0.0") & " minutes per delivery against a city " & _
                                       "average of " & Format$(cityAvg, "0.0") & " on " & _
                                       CStr(RiderDeliv(j)) & " deliveries", _
                                       "Incentive design: pay for volume, not only speed"
                            End If
                        End If
                    End If
                End If
            Next j
        End If
    Next i

    SortExceptions
End Sub

Private Function CityAverageLeg(ByVal cityIdx As Long) As Double
    Dim i As Long
    Dim total As Double
    Dim n As Long

    For i = 0 To RiderCount - 1
        If Riders(i).CityIdx = cityIdx Then
            total = total + RiderLegSum(i)
            n = n + RiderLegCount(i)
        End If
    Next i
    If n > 0 Then CityAverageLeg = total / n
End Function

Private Function CityMedianDeliveries(ByVal cityIdx As Long) As Double
    Dim i As Long
    Dim n As Long
    Dim vals() As Double
    Dim gap As Long
    Dim j As Long
    Dim tmp As Double

    For i = 0 To RiderCount - 1
        If Riders(i).CityIdx = cityIdx Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ReDim vals(0 To n - 1)
    n = 0
    For i = 0 To RiderCount - 1
        If Riders(i).CityIdx = cityIdx Then
            vals(n) = RiderDeliv(i)
            n = n + 1
        End If
    Next i

    gap = n \ 2
    Do While gap > 0
        For i = gap To n - 1
            tmp = vals(i)
            j = i
            Do While j >= gap
                If vals(j - gap) <= tmp Then Exit Do
                vals(j) = vals(j - gap)
                j = j - gap
            Loop
            vals(j) = tmp
        Next i
        gap = gap \ 2
    Loop

    CityMedianDeliveries = vals(n \ 2)
End Function

Public Sub SortExceptions()
    Dim i As Long
    Dim j As Long
    Dim tmp As ExcRow

    For i = 1 To ExcCount - 1
        tmp = Exc(i)
        j = i - 1
        Do While j >= 0
            If Exc(j).MoneyUsd >= tmp.MoneyUsd Then Exit Do
            Exc(j + 1) = Exc(j)
            j = j - 1
        Loop
        Exc(j + 1) = tmp
    Next i
End Sub

Public Function ExcMoneyByCategory(ByVal category As String) As Double
    Dim i As Long
    For i = 0 To ExcCount - 1
        If StrComp(Exc(i).Category, category, vbTextCompare) = 0 Then
            ExcMoneyByCategory = ExcMoneyByCategory + Exc(i).MoneyUsd
        End If
    Next i
End Function

Public Function ExcCountByCategory(ByVal category As String) As Long
    Dim i As Long
    For i = 0 To ExcCount - 1
        If StrComp(Exc(i).Category, category, vbTextCompare) = 0 Then
            ExcCountByCategory = ExcCountByCategory + 1
        End If
    Next i
End Function
