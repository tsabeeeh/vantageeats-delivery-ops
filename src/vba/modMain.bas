Attribute VB_Name = "modMain"
Option Explicit

' ===========================================================================
'  modMain - the four buttons on 01_ControlPanel
'  Each one can be pressed on its own; each one loads what it needs first, so
'  nobody has to remember an order of operations.
' ===========================================================================

Public Sub RefreshAnalysis()
    Dim t0 As Single

    t0 = Timer
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.StatusBar = "Loading raw data ..."

    SetStatus "Working: loading the raw sheets ..."
    LoadAllData

    Application.StatusBar = "Aggregating orders ..."
    SetStatus "Working: aggregating " & Format$(OrderCount, "#,##0") & " orders ..."
    BuildAggregates
    RunSettlement

    Application.StatusBar = "Writing the summary ..."
    SetStatus "Working: writing 11_Summary ..."
    WriteSummary

    Application.ScreenUpdating = True
    Application.StatusBar = False
    SetStatus "Ready. Analysis refreshed in " & Format$(Timer - t0, "0.0") & "s over " & _
              Format$(OrderCount, "#,##0") & " orders."
    LogStep "1. Refresh analysis", OrderCount, Timer - t0, "summary rebuilt"
    Exit Sub

Failed:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    SetStatus "Stopped: " & Err.Description
    LogStep "1. Refresh analysis", 0, Timer - t0, "ERROR: " & Err.Description
    MsgBox "The refresh stopped." & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

Public Sub RebuildSummary()
    Dim t0 As Single

    t0 = Timer
    On Error GoTo Failed
    Application.ScreenUpdating = False

    If Not DataLoaded Then
        SetStatus "Working: data not loaded yet, loading it first ..."
        LoadAllData
        BuildAggregates
        RunSettlement
    End If

    SetStatus "Working: rebuilding 11_Summary ..."
    WriteSummary

    Application.ScreenUpdating = True
    SetStatus "Ready. Summary rebuilt in " & Format$(Timer - t0, "0.0") & "s."
    LogStep "2. Rebuild summary", OrderCount, Timer - t0, "summary rebuilt"
    Exit Sub

Failed:
    Application.ScreenUpdating = True
    SetStatus "Stopped: " & Err.Description
    LogStep "2. Rebuild summary", 0, Timer - t0, "ERROR: " & Err.Description
    MsgBox "The summary rebuild stopped." & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

Public Sub ExportExceptionReport()
    Dim t0 As Single
    Dim path As String

    t0 = Timer
    On Error GoTo Failed
    Application.ScreenUpdating = False

    If Not DataLoaded Then
        SetStatus "Working: loading the raw sheets ..."
        LoadAllData
        BuildAggregates
        RunSettlement
    End If

    SetStatus "Working: testing the exception rules ..."
    DetectExceptions

    SetStatus "Working: writing 12_Exceptions ..."
    WriteExceptions

    SetStatus "Working: exporting the CSV copy ..."
    path = ExportExceptionCsv()

    Application.ScreenUpdating = True
    SetStatus "Ready. " & Format$(ExcCount, "#,##0") & " exceptions written; CSV saved to " & path
    LogStep "3. Export exception report", OrderCount, Timer - t0, Format$(ExcCount, "#,##0") & " exceptions"
    MsgBox Format$(ExcCount, "#,##0") & " exceptions written." & vbCrLf & vbCrLf & _
           "A copy of the log was saved next to this workbook:" & vbCrLf & path, _
           vbInformation, APP_NAME
    Exit Sub

Failed:
    Application.ScreenUpdating = True
    SetStatus "Stopped: " & Err.Description
    LogStep "3. Export exception report", 0, Timer - t0, "ERROR: " & Err.Description
    MsgBox "The exception export stopped." & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

Public Sub ReconcileNow()
    Dim t0 As Single

    t0 = Timer
    On Error GoTo Failed
    Application.ScreenUpdating = False

    If Not DataLoaded Then
        SetStatus "Working: loading the raw sheets ..."
        LoadAllData
        BuildAggregates
    End If

    SetStatus "Working: matching orders, payments, refunds and payouts ..."
    RunSettlement

    SetStatus "Working: writing 13_Reconciliation ..."
    WriteReconciliation

    Application.ScreenUpdating = True
    SetStatus "Ready. Reconciliation finished: difference " & Format$(RcDifference, "#,##0.00") & _
              " USD, unexplained " & Format$(RcUnexplained, "#,##0.00") & " USD."
    LogStep "4. Reconcile", OrderCount, Timer - t0, "difference " & Format$(RcDifference, "#,##0.00")
    Exit Sub

Failed:
    Application.ScreenUpdating = True
    SetStatus "Stopped: " & Err.Description
    LogStep "4. Reconcile", 0, Timer - t0, "ERROR: " & Err.Description
    MsgBox "The reconciliation stopped." & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

Public Sub RunAll()
    Dim t0 As Single
    Dim path As String

    t0 = Timer
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.StatusBar = "Running the full refresh ..."

    SetStatus "Working: loading the raw sheets ..."
    LoadAllData
    BuildAggregates
    RunSettlement

    SetStatus "Working: writing the summary ..."
    WriteSummary

    SetStatus "Working: testing the exception rules ..."
    DetectExceptions
    WriteExceptions
    path = ExportExceptionCsv()

    SetStatus "Working: writing the reconciliation ..."
    WriteReconciliation

    SetStatus "Working: writing the manager report ..."
    WriteManagerReport

    Application.ScreenUpdating = True
    Application.StatusBar = False
    SetStatus "Ready. Full run finished in " & Format$(Timer - t0, "0.0") & "s: " & _
              Format$(OrderCount, "#,##0") & " orders, " & Format$(ExcCount, "#,##0") & _
              " exceptions, difference " & Format$(RcDifference, "#,##0.00") & " USD."
    LogStep "Full run", OrderCount, Timer - t0, "all sheets rebuilt"
    Exit Sub

Failed:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    SetStatus "Stopped: " & Err.Description
    LogStep "Full run", 0, Timer - t0, "ERROR: " & Err.Description
    MsgBox "The run stopped." & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

' A small helper for anyone reading the code in the editor: shows what the
' workbook holds without touching any sheet.
Public Sub ShowDataStatus()
    MsgBox "Loaded: " & CStr(DataLoaded) & vbCrLf & _
           "Orders: " & Format$(OrderCount, "#,##0") & vbCrLf & _
           "Payments: " & Format$(PaymentCount, "#,##0") & vbCrLf & _
           "Refunds: " & Format$(RefundCount, "#,##0") & vbCrLf & _
           "Payouts: " & Format$(PayoutCount, "#,##0") & vbCrLf & _
           "Cities: " & CStr(CityCount) & ", zones: " & CStr(ZoneCount) & _
           ", restaurants: " & CStr(RestCount) & ", riders: " & CStr(RiderCount), _
           vbInformation, APP_NAME
End Sub
