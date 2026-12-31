Attribute VB_Name = "modReconcile"
Option Explicit

' ===========================================================================
'  modReconcile - the settlement control
'  Four sources must agree: orders, payments, refunds and rider payouts.
'  Every gap is named and sized; the leftover is the unexplained residual.
' ===========================================================================

Public RcOrdersValue As Double
Public RcPaymentsSettled As Double
Public RcUnremitted As Double
Public RcDuplicatePayments As Double
Public RcRefundsSettled As Double
Public RcRefundsPending As Double
Public RcPayoutsPaid As Double
Public RcExpectedRiderCost As Double
Public RcPayoutVariance As Double
Public RcDuplicatePayouts As Double
Public RcActualNet As Double
Public RcExpectedNet As Double
Public RcDifference As Double
Public RcExplained As Double
Public RcUnexplained As Double

Public Sub RunSettlement()
    Dim i As Long
    Dim ordIdx As Long
    Dim ctry As Long
    Dim seen() As Boolean
    Dim payoutSeen() As Boolean
    Dim slot As Long
    Dim valueLocal As Double
    Dim expectedLocal As Double
    Dim cidx As Long

    RcOrdersValue = 0
    RcPaymentsSettled = 0
    RcUnremitted = 0
    RcDuplicatePayments = 0
    RcRefundsSettled = 0
    RcRefundsPending = 0
    RcPayoutsPaid = 0
    RcExpectedRiderCost = 0
    RcDuplicatePayouts = 0

    If OrderCount > 0 Then
        ' order value of everything that was not cancelled
        For i = 0 To OrderCount - 1
            If Orders(i).Status <> 2 Then
                valueLocal = Orders(i).Basket + Orders(i).Fee - Orders(i).Promo
                RcOrdersValue = RcOrdersValue + UsdOf(valueLocal, CountryOfCityIdx(Orders(i).CityIdx))
            End If
        Next i

        ' expected rider cost from the country pay rules, per delivered order
        For i = 0 To OrderCount - 1
            If Orders(i).Status <> 2 And Orders(i).RiderIdx >= 0 Then
                If Orders(i).Status = 1 Then
                    expectedLocal = Riders(Orders(i).RiderIdx).PerDrop + _
                                    Orders(i).Distance * Riders(Orders(i).RiderIdx).PerKm
                    RcExpectedRiderCost = RcExpectedRiderCost + _
                        UsdOf(expectedLocal, CountryOfCityIdx(Riders(Orders(i).RiderIdx).CityIdx))
                End If
            End If
        Next i
    End If

    ' payments: settled, unremitted and captured twice
    If PaymentCount > 0 And OrderCount > 0 Then
        ReDim seen(0 To OrderCount - 1)
        For i = 0 To PaymentCount - 1
            ctry = Payments(i).CtryIdx
            If Payments(i).Status = 2 Then
                RcUnremitted = RcUnremitted + UsdOf(Payments(i).Amount, ctry)
            Else
                RcPaymentsSettled = RcPaymentsSettled + UsdOf(Payments(i).Amount, ctry)
                ordIdx = Payments(i).OrderIdx
                If ordIdx >= 0 Then
                    If seen(ordIdx) Then
                        RcDuplicatePayments = RcDuplicatePayments + UsdOf(Payments(i).Amount, ctry)
                    Else
                        seen(ordIdx) = True
                    End If
                End If
            End If
        Next i
    End If

    ' refunds: settled, approved but not deducted, and the customer view
    If RefundCount > 0 Then
        For i = 0 To RefundCount - 1
            ctry = Refunds(i).CtryIdx
            Select Case Refunds(i).Status
                Case 1
                    RcRefundsSettled = RcRefundsSettled + UsdOf(Refunds(i).Amount, ctry)
                Case 2
                    RcRefundsPending = RcRefundsPending + UsdOf(Refunds(i).Amount, ctry)
            End Select

            If Refunds(i).Status <> 3 Then
                ordIdx = Refunds(i).OrderIdx
                If ordIdx >= 0 Then
                    cidx = Orders(ordIdx).CustIdx
                    If cidx >= 0 Then
                        CustRefunds(cidx) = CustRefunds(cidx) + 1
                        CustRefundUsd(cidx) = CustRefundUsd(cidx) + UsdOf(Refunds(i).Amount, ctry)
                    End If
                End If
            End If
        Next i
    End If

    ' rider payouts: paid, and any rider-week paid twice
    If PayoutCount > 0 Then
        ReDim payoutSeen(0 To MaxLong2(RiderCount, 1) * 32)
        For i = 0 To PayoutCount - 1
            ctry = Payouts(i).CtryIdx
            RcPayoutsPaid = RcPayoutsPaid + UsdOf(Payouts(i).Gross, ctry)
            If Payouts(i).RiderIdx >= 0 And Payouts(i).WeekIdx >= 0 Then
                slot = Payouts(i).RiderIdx * 32 + Payouts(i).WeekIdx
                If payoutSeen(slot) Then
                    RcDuplicatePayouts = RcDuplicatePayouts + UsdOf(Payouts(i).Gross, ctry)
                Else
                    payoutSeen(slot) = True
                End If
            End If
        Next i
    End If

    RcPayoutVariance = RcPayoutsPaid - RcExpectedRiderCost
    RcActualNet = RcPaymentsSettled - RcRefundsSettled - RcPayoutsPaid
    RcExpectedNet = RcOrdersValue - (RcRefundsSettled + RcRefundsPending) - RcExpectedRiderCost
    RcDifference = RcActualNet - RcExpectedNet
    RcExplained = RcDuplicatePayments - RcUnremitted + RcRefundsPending - RcPayoutVariance
    RcUnexplained = RcDifference - RcExplained
End Sub

Private Function MaxLong2(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLong2 = a Else MaxLong2 = b
End Function
