Attribute VB_Name = "modConfig"
Option Explicit

' ===========================================================================
'  modConfig - everything the analysis is allowed to assume
'  Every threshold and rate is read from a named range in 02_Settings. If a
'  name is missing the workbook stops with a message that says which one.
' ===========================================================================

Public Type AppConfig
    PeriodStart As Double
    PeriodEnd As Double
    ReportingCcy As String
    SlaBuffer As Double
    SlaBreachPct As Double
    SlaCreditPct As Double
    RestPrepLateMin As Double
    RestLatePct As Double
    MinOrders As Long
    RefundMinCount As Long
    RefundMinUsd As Double
    PromoRepeatUses As Long
    FirstOrderCodes As String
    RiderMinPerWeek As Double
    RiderFastVarPct As Double
    RiderCherryPct As Double
    CancelPct As Double
    ReconTolerance As Double
End Type

Public Cfg As AppConfig

Public FxNames() As String
Public FxRates() As Double
Public FxCount As Long

Public Sub LoadConfig()
    Dim tbl As Range
    Dim r As Long

    Cfg.PeriodStart = ConfigNumber("cfgPeriodStart")
    Cfg.PeriodEnd = ConfigNumber("cfgPeriodEnd")
    Cfg.ReportingCcy = ConfigText("cfgCurrency")

    Cfg.SlaBuffer = ConfigNumber("thrSlaBuffer")
    Cfg.SlaBreachPct = ConfigNumber("thrSlaBreachPct")
    Cfg.SlaCreditPct = ConfigNumber("thrSlaCreditPct")

    Cfg.RestPrepLateMin = ConfigNumber("thrRestPrepLateMin")
    Cfg.RestLatePct = ConfigNumber("thrRestLatePct")
    Cfg.MinOrders = CLng(ConfigNumber("thrMinOrders"))

    Cfg.RefundMinCount = CLng(ConfigNumber("thrRefundMinCount"))
    Cfg.RefundMinUsd = ConfigNumber("thrRefundMinUsd")
    Cfg.PromoRepeatUses = CLng(ConfigNumber("thrPromoRepeatUses"))
    Cfg.FirstOrderCodes = ConfigText("cfgFirstOrderCodes")

    Cfg.RiderMinPerWeek = ConfigNumber("thrRiderMinPerWeek")
    Cfg.RiderFastVarPct = ConfigNumber("thrRiderFastVarPct")
    Cfg.RiderCherryPct = ConfigNumber("thrRiderCherryPct")

    Cfg.CancelPct = ConfigNumber("thrCancelPct")
    Cfg.ReconTolerance = ConfigNumber("thrReconTolerance")

    ' FX table: ccy in column 1, units per USD in column 2
    Set tbl = ThisWorkbook.Names("cfgFxTable").RefersToRange
    FxCount = tbl.Rows.Count
    ReDim FxNames(0 To FxCount - 1)
    ReDim FxRates(0 To FxCount - 1)
    For r = 1 To FxCount
        FxNames(r - 1) = CStr(tbl.Cells(r, 1).Value)
        FxRates(r - 1) = CDbl(tbl.Cells(r, 2).Value)
    Next r
End Sub

Public Function FxFor(ByVal ccy As String) As Double
    Dim i As Long

    For i = 0 To FxCount - 1
        If StrComp(FxNames(i), ccy, vbTextCompare) = 0 Then
            FxFor = FxRates(i)
            Exit Function
        End If
    Next i

    Err.Raise vbObjectError + 1010, "modConfig.FxFor", _
              "No FX rate in 02_Settings for currency '" & ccy & "'."
End Function

' The first-order promotion codes are held in Settings as a comma separated
' list, so the abuse rule follows the campaign list without a code change.
Public Function IsFirstOrderCode(ByVal code As String) As Boolean
    Dim items() As String
    Dim i As Long

    If Len(Trim$(code)) = 0 Then Exit Function
    items = Split(Cfg.FirstOrderCodes, ",")
    For i = LBound(items) To UBound(items)
        If StrComp(Trim$(items(i)), Trim$(code), vbTextCompare) = 0 Then
            IsFirstOrderCode = True
            Exit Function
        End If
    Next i
End Function
