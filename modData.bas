Attribute VB_Name = "modData"
Option Explicit

' ===========================================================================
'  modData - loads the raw sheets into memory once, then everything else in
'  the workbook works from arrays. Sheet names are asked for by name; column
'  positions are declared once, here, so a moved column is a one-line change.
' ===========================================================================

' --- dimension records ----------------------------------------------------

Public Type CountryRec
    Name As String
    Ccy As String
    Fx As Double
End Type

Public Type CityRec
    Key As String
    Name As String
    CountryIdx As Long
End Type

Public Type ZoneRec
    Id As String
    Name As String
    CityIdx As Long
    Sla As Double
    Shortage As Boolean
End Type

Public Type RestRec
    Id As String
    Name As String
    CityIdx As Long
    Commission As Double
    PrepProfile As String
End Type

Public Type RiderRec
    Id As String
    CityIdx As Long
    PerDrop As Double
    PerKm As Double
End Type

' --- fact records ---------------------------------------------------------

Public Type OrderRec
    Id As String
    Created As Double
    Dispatched As Double
    PickedUp As Double
    Delivered As Double
    Basket As Double
    Promo As Double
    Fee As Double
    Distance As Double
    CityIdx As Long
    ZoneIdx As Long
    RestIdx As Long
    RiderIdx As Long
    CustIdx As Long
    Status As Long              ' 1 delivered, 2 cancelled, 3 failed
    Method As Long              ' 1 cash on delivery, 2 card, 3 wallet
    FirstOrderPromo As Boolean
End Type

Public Type PayRec
    OrderIdx As Long
    Amount As Double
    CtryIdx As Long
    Status As Long              ' 1 settled, 2 not remitted
End Type

Public Type RefundRec
    OrderIdx As Long
    Amount As Double
    CtryIdx As Long
    Status As Long              ' 1 settled, 2 approved - not deducted, 3 rejected
End Type

Public Type PayoutRec
    RiderIdx As Long
    Gross As Double
    CtryIdx As Long
    WeekIdx As Long
End Type

' --- module state ---------------------------------------------------------

Public Countries() As CountryRec
Public CountryCount As Long
Public Cities() As CityRec
Public CityCount As Long
Public Zones() As ZoneRec
Public ZoneCount As Long
Public Rests() As RestRec
Public RestCount As Long
Public Riders() As RiderRec
Public RiderCount As Long

Public CustIds() As String
Public CustCityIdx() As Long
Public CustSorted() As String
Public CustPos() As Long
Public CustCount As Long

Public Orders() As OrderRec
Public OrderCount As Long
Public OrderSorted() As String
Public OrderPos() As Long

Public Payments() As PayRec
Public PaymentCount As Long
Public Refunds() As RefundRec
Public RefundCount As Long
Public Payouts() As PayoutRec
Public PayoutCount As Long

Public DataLoaded As Boolean

' --- index helpers --------------------------------------------------------

' Countries and cities are created once, from the zones sheet, which is the
' only sheet that carries both the country and its currency. Everything else
' looks them up and stops with a message if a key is unknown.
Public Function CountryIdxByName(ByVal countryName As String) As Long
    Dim i As Long

    For i = 0 To CountryCount - 1
        If StrComp(Countries(i).Name, countryName, vbTextCompare) = 0 Then
            CountryIdxByName = i
            Exit Function
        End If
    Next i
    CountryIdxByName = -1
End Function

Private Function EnsureCountry(ByVal countryName As String, ByVal ccy As String) As Long
    Dim idx As Long

    idx = CountryIdxByName(countryName)
    If idx >= 0 Then
        EnsureCountry = idx
        Exit Function
    End If

    ReDim Preserve Countries(0 To CountryCount)
    Countries(CountryCount).Name = countryName
    Countries(CountryCount).Ccy = ccy
    Countries(CountryCount).Fx = FxFor(ccy)
    EnsureCountry = CountryCount
    CountryCount = CountryCount + 1
End Function

Public Function CityIdxByKey(ByVal countryName As String, ByVal cityName As String) As Long
    Dim i As Long
    Dim key As String

    key = countryName & "|" & cityName
    For i = 0 To CityCount - 1
        If StrComp(Cities(i).Key, key, vbTextCompare) = 0 Then
            CityIdxByKey = i
            Exit Function
        End If
    Next i
    CityIdxByKey = -1
End Function

Private Function EnsureCity(ByVal countryName As String, ByVal cityName As String, _
                            ByVal countryIdx As Long) As Long
    Dim idx As Long

    idx = CityIdxByKey(countryName, cityName)
    If idx >= 0 Then
        EnsureCity = idx
        Exit Function
    End If

    ReDim Preserve Cities(0 To CityCount)
    Cities(CityCount).Key = countryName & "|" & cityName
    Cities(CityCount).Name = cityName
    Cities(CityCount).CountryIdx = countryIdx
    EnsureCity = CityCount
    CityCount = CityCount + 1
End Function

Public Function RequireCity(ByVal countryName As String, ByVal cityName As String) As Long
    RequireCity = CityIdxByKey(countryName, cityName)
    If RequireCity < 0 Then
        Err.Raise vbObjectError + 1020, "modData.RequireCity", _
                  "City '" & cityName & "' (" & countryName & ") is not in 07_Zones."
    End If
End Function

Public Function RequireCountry(ByVal countryName As String) As Long
    RequireCountry = CountryIdxByName(countryName)
    If RequireCountry < 0 Then
        Err.Raise vbObjectError + 1021, "modData.RequireCountry", _
                  "Country '" & countryName & "' is not in 07_Zones."
    End If
End Function

Public Function UsdOf(ByVal amountLocal As Double, ByVal ctryIdx As Long) As Double
    If ctryIdx < 0 Or ctryIdx >= CountryCount Then
        UsdOf = 0
    ElseIf Countries(ctryIdx).Fx <= 0 Then
        UsdOf = 0
    Else
        UsdOf = amountLocal / Countries(ctryIdx).Fx
    End If
End Function

Public Function CityName(ByVal cityIdx As Long) As String
    If cityIdx >= 0 And cityIdx < CityCount Then CityName = Cities(cityIdx).Name
End Function

Public Function CountryOfCity(ByVal cityIdx As Long) As String
    Dim c As Long
    If cityIdx < 0 Or cityIdx >= CityCount Then Exit Function
    c = Cities(cityIdx).CountryIdx
    If c >= 0 And c < CountryCount Then CountryOfCity = Countries(c).Name
End Function

Public Function CountryOfCityIdx(ByVal cityIdx As Long) As Long
    If cityIdx >= 0 And cityIdx < CityCount Then CountryOfCityIdx = Cities(cityIdx).CountryIdx
End Function

Public Function MarketLabel(ByVal cityIdx As Long) As String
    MarketLabel = CountryOfCity(cityIdx) & " / " & CityName(cityIdx)
End Function

' --- loaders --------------------------------------------------------------

Public Sub LoadDimensions()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim v As Variant
    Dim r As Long
    Dim ci As Long

    CountryCount = 0
    CityCount = 0
    ZoneCount = 0
    RestCount = 0
    RiderCount = 0
    ReDim Countries(0 To 0)
    ReDim Cities(0 To 0)
    ReDim Zones(0 To 0)
    ReDim Rests(0 To 0)
    ReDim Riders(0 To 0)

    ' zones first: they define the countries, the currencies and the promise
    Set ws = SheetByName("07_Zones")
    lastRow = LastRowOf(ws)
    If lastRow >= 2 Then
        v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 11)).Value
        ReDim Zones(0 To UBound(v, 1) - 1)
        For r = 1 To UBound(v, 1)
            ' column 1 id, 2 name, 3 country, 4 city, 5 currency, 6 sla, 11 shortage
            ci = EnsureCity(CStr(v(r, 3)), CStr(v(r, 4)), EnsureCountry(CStr(v(r, 3)), CStr(v(r, 5))))
            Zones(ZoneCount).Id = CStr(v(r, 1))
            Zones(ZoneCount).Name = CStr(v(r, 2))
            Zones(ZoneCount).CityIdx = ci
            Zones(ZoneCount).Sla = CDbl(v(r, 6))
            Zones(ZoneCount).Shortage = (StrComp(CStr(v(r, 11)), "Yes", vbTextCompare) = 0)
            ZoneCount = ZoneCount + 1
        Next r
    End If

    Set ws = SheetByName("08_Restaurants")
    lastRow = LastRowOf(ws)
    If lastRow >= 2 Then
        v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 12)).Value
        ReDim Rests(0 To UBound(v, 1) - 1)
        For r = 1 To UBound(v, 1)
            ' 1 id, 2 name, 3 country, 4 city, 9 commission, 8 prep profile
            Rests(RestCount).Id = CStr(v(r, 1))
            Rests(RestCount).Name = CStr(v(r, 2))
            Rests(RestCount).CityIdx = RequireCity(CStr(v(r, 3)), CStr(v(r, 4)))
            Rests(RestCount).PrepProfile = CStr(v(r, 8))
            Rests(RestCount).Commission = CDbl(v(r, 9))
            RestCount = RestCount + 1
        Next r
    End If

    Set ws = SheetByName("09_Riders")
    lastRow = LastRowOf(ws)
    If lastRow >= 2 Then
        v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 10)).Value
        ReDim Riders(0 To UBound(v, 1) - 1)
        For r = 1 To UBound(v, 1)
            ' 1 id, 2 country, 3 city, 8 per drop, 9 per km
            Riders(RiderCount).Id = CStr(v(r, 1))
            Riders(RiderCount).CityIdx = RequireCity(CStr(v(r, 2)), CStr(v(r, 3)))
            Riders(RiderCount).PerDrop = CDbl(v(r, 8))
            Riders(RiderCount).PerKm = CDbl(v(r, 9))
            RiderCount = RiderCount + 1
        Next r
    End If

    BuildDimensionIndexes
End Sub

Private Sub BuildDimensionIndexes()
    Dim i As Long

    ' customers: ids only, plus a sorted copy for binary search
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim v As Variant

    Set ws = SheetByName("10_Customers")
    lastRow = LastRowOf(ws)
    CustCount = 0
    If lastRow >= 2 Then
        v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 3)).Value
        If IsArray(v) Then
            ReDim CustIds(0 To UBound(v, 1) - 1)
            ReDim CustCityIdx(0 To UBound(v, 1) - 1)
            For i = 1 To UBound(v, 1)
                CustIds(CustCount) = CStr(v(i, 1))
                CustCityIdx(CustCount) = RequireCity(CStr(v(i, 2)), CStr(v(i, 3)))
                CustCount = CustCount + 1
            Next i
        Else
            ReDim CustIds(0 To 0)
            ReDim CustCityIdx(0 To 0)
            CustIds(0) = CStr(v)
            CustCityIdx(0) = -1
            CustCount = 1
        End If
    End If

    If CustCount > 0 Then
        CustSorted = CustIds
        ReDim CustPos(0 To CustCount - 1)
        For i = 0 To CustCount - 1
            CustPos(i) = i
        Next i
        SortKeysWithPos CustSorted, CustPos, CustCount
    End If
End Sub

Public Function ZoneIdxOf(ByVal zoneId As String) As Long
    Dim i As Long
    For i = 0 To ZoneCount - 1
        If StrComp(Zones(i).Id, zoneId, vbTextCompare) = 0 Then
            ZoneIdxOf = i
            Exit Function
        End If
    Next i
    ZoneIdxOf = -1
End Function

Public Function RestIdxOf(ByVal restId As String) As Long
    Dim i As Long
    For i = 0 To RestCount - 1
        If StrComp(Rests(i).Id, restId, vbTextCompare) = 0 Then
            RestIdxOf = i
            Exit Function
        End If
    Next i
    RestIdxOf = -1
End Function

Public Function RiderIdxOf(ByVal riderId As String) As Long
    Dim i As Long
    For i = 0 To RiderCount - 1
        If StrComp(Riders(i).Id, riderId, vbTextCompare) = 0 Then
            RiderIdxOf = i
            Exit Function
        End If
    Next i
    RiderIdxOf = -1
End Function

Public Function CustIdxOf(ByVal custId As String) As Long
    Dim p As Long
    If CustCount = 0 Then
        CustIdxOf = -1
        Exit Function
    End If
    p = BinarySearch(CustSorted, CustCount, custId)
    If p < 0 Then
        CustIdxOf = -1
    Else
        CustIdxOf = CustPos(p)
    End If
End Function

Public Function OrderIdxOf(ByVal orderId As String) As Long
    Dim p As Long
    If OrderCount = 0 Then
        OrderIdxOf = -1
        Exit Function
    End If
    p = BinarySearch(OrderSorted, OrderCount, orderId)
    If p < 0 Then
        OrderIdxOf = -1
    Else
        OrderIdxOf = OrderPos(p)
    End If
End Function

' --- orders ---------------------------------------------------------------

Public Sub LoadOrders()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim v As Variant
    Dim r As Long
    Dim i As Long
    Dim statusText As String
    Dim methodText As String

    Set ws = SheetByName("03_Orders")
    lastRow = LastRowOf(ws)
    OrderCount = 0
    If lastRow < 2 Then Exit Sub

    v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 24)).Value
    ReDim Orders(0 To UBound(v, 1) - 1)

    For r = 1 To UBound(v, 1)
        With Orders(OrderCount)
            .Id = CStr(v(r, 1))
            .Created = ParseStamp(CStr(v(r, 2)))
            .CityIdx = RequireCity(CStr(v(r, 4)), CStr(v(r, 5)))
            .ZoneIdx = ZoneIdxOf(CStr(v(r, 6)))
            .RestIdx = RestIdxOf(CStr(v(r, 8)))
            .RiderIdx = RiderIdxOf(CStr(v(r, 9)))
            .CustIdx = CustIdxOf(CStr(v(r, 10)))
            .Basket = CDbl(v(r, 12))
            .Promo = CDbl(v(r, 14))
            .Fee = CDbl(v(r, 15))
            .FirstOrderPromo = IsFirstOrderCode(CStr(v(r, 13)))
            .Dispatched = ParseStamp(CStr(v(r, 17)))
            .PickedUp = ParseStamp(CStr(v(r, 18)))
            .Delivered = ParseStamp(CStr(v(r, 19)))
            .Distance = CDbl(v(r, 23))

            statusText = CStr(v(r, 20))
            Select Case statusText
                Case "Delivered": .Status = 1
                Case "Cancelled": .Status = 2
                Case "Failed": .Status = 3
                Case Else: .Status = 0
            End Select

            methodText = CStr(v(r, 16))
            Select Case methodText
                Case "Cash on delivery": .Method = 1
                Case "Card": .Method = 2
                Case "Wallet": .Method = 3
                Case Else: .Method = 0
            End Select
        End With
        OrderCount = OrderCount + 1
    Next r

    ' sorted order ids for payment and refund matching
    ReDim OrderSorted(0 To OrderCount - 1)
    ReDim OrderPos(0 To OrderCount - 1)
    For i = 0 To OrderCount - 1
        OrderSorted(i) = Orders(i).Id
        OrderPos(i) = i
    Next i
    SortKeysWithPos OrderSorted, OrderPos, OrderCount
End Sub

' --- payments, refunds, payouts ------------------------------------------

Public Sub LoadPayments()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim v As Variant
    Dim r As Long
    Dim statusText As String

    Set ws = SheetByName("04_Payments")
    lastRow = LastRowOf(ws)
    PaymentCount = 0
    If lastRow < 2 Then Exit Sub

    v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 8)).Value
    ReDim Payments(0 To UBound(v, 1) - 1)

    For r = 1 To UBound(v, 1)
        Payments(PaymentCount).OrderIdx = OrderIdxOf(CStr(v(r, 2)))
        Payments(PaymentCount).CtryIdx = RequireCountry(CStr(v(r, 3)))
        Payments(PaymentCount).Amount = CDbl(v(r, 5))
        statusText = CStr(v(r, 7))
        If StrComp(statusText, "Not remitted", vbTextCompare) = 0 Then
            Payments(PaymentCount).Status = 2
        Else
            Payments(PaymentCount).Status = 1
        End If
        PaymentCount = PaymentCount + 1
    Next r
End Sub

Public Sub LoadRefunds()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim v As Variant
    Dim r As Long
    Dim statusText As String

    Set ws = SheetByName("05_Refunds")
    lastRow = LastRowOf(ws)
    RefundCount = 0
    If lastRow < 2 Then Exit Sub

    v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 9)).Value
    ReDim Refunds(0 To UBound(v, 1) - 1)

    For r = 1 To UBound(v, 1)
        Refunds(RefundCount).OrderIdx = OrderIdxOf(CStr(v(r, 2)))
        Refunds(RefundCount).CtryIdx = RequireCountry(CStr(v(r, 3)))
        Refunds(RefundCount).Amount = CDbl(v(r, 6))
        statusText = CStr(v(r, 8))
        Select Case statusText
            Case "Settled": Refunds(RefundCount).Status = 1
            Case "Approved - not deducted": Refunds(RefundCount).Status = 2
            Case Else: Refunds(RefundCount).Status = 3
        End Select
        RefundCount = RefundCount + 1
    Next r
End Sub

Public Sub LoadPayouts()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim v As Variant
    Dim r As Long
    Dim wk As Long

    Set ws = SheetByName("06_Payouts")
    lastRow = LastRowOf(ws)
    PayoutCount = 0
    If lastRow < 2 Then Exit Sub

    v = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 9)).Value
    ReDim Payouts(0 To UBound(v, 1) - 1)

    For r = 1 To UBound(v, 1)
        Payouts(PayoutCount).RiderIdx = RiderIdxOf(CStr(v(r, 2)))
        Payouts(PayoutCount).CtryIdx = RequireCountry(CStr(v(r, 3)))
        Payouts(PayoutCount).Gross = CDbl(v(r, 7))
        wk = WeekIndexOf(ParseStamp(CStr(v(r, 5)) & " 00:00:00"))
        Payouts(PayoutCount).WeekIdx = wk
        PayoutCount = PayoutCount + 1
    Next r
End Sub

Public Function WeekIndexOf(ByVal stamp As Double) As Long
    Dim wk As Long
    If stamp <= 0 Then
        WeekIndexOf = -1
        Exit Function
    End If
    wk = Int((stamp - Cfg.PeriodStart) / 7)
    If wk < 0 Then wk = 0
    If wk > 31 Then wk = 31
    WeekIndexOf = wk
End Function

Public Sub LoadAllData()
    Dim t0 As Single

    t0 = Timer
    LoadConfig
    LoadDimensions
    LogStep "Dimensions (zones, restaurants, riders, customers)", _
            ZoneCount + RestCount + RiderCount + CustCount, Timer - t0, "loaded"

    t0 = Timer
    LoadOrders
    LogStep "Orders", OrderCount, Timer - t0, "loaded"

    t0 = Timer
    LoadPayments
    LogStep "Payments", PaymentCount, Timer - t0, "loaded"

    t0 = Timer
    LoadRefunds
    LogStep "Refunds", RefundCount, Timer - t0, "loaded"

    t0 = Timer
    LoadPayouts
    LogStep "Rider payouts", PayoutCount, Timer - t0, "loaded"

    DataLoaded = True
End Sub
