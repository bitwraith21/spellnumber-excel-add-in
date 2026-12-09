Attribute VB_Name = "DonationReminder"
Option Explicit

Private Const SettingsApp As String = "SpellNumber"
Private Const SettingsSection As String = "DonationReminder"
Private Const MorningHour As Long = 9
Private Const AfternoonHour As Long = 15
Private Const SlotHours As Long = 3
Private scheduledAt As Date
Private shownOn(1 To 2) As Date
Private popup As Workbook

Public Sub StartSpellNumberDonationReminders()
    CancelScheduledReminder
    ScheduleReminder True
End Sub

Public Sub StopSpellNumberDonationReminders()
    CancelScheduledReminder
    On Error Resume Next
    If PopupIsOpen() Then popup.Close SaveChanges:=False
    Set popup = Nothing
End Sub

Public Sub SpellNumberDonationTimer()
    Dim slot As Long
    Dim today As Date
    scheduledAt = 0
    On Error GoTo ScheduleNext

    today = Date
    slot = CurrentSlot(Now)
    If slot > 0 Then
        If Not SlotWasShown(slot, today) And Not PopupIsOpen() Then
            ShowSpellNumberDonationReminder
            shownOn(slot) = today
            SaveSetting SettingsApp, SettingsSection, CStr(slot), DayKey(today)
        End If
    End If

ScheduleNext:
    ScheduleReminder False
End Sub

Public Sub ShowSpellNumberDonationReminder()
    If PopupIsOpen() Then Exit Sub

    ThisWorkbook.Worksheets("Support SpellNumber").Copy
    Set popup = Application.ActiveWorkbook

    ' Window sizing can depend on the host's current window mode.
    On Error Resume Next
    With popup.Windows(1)
        .Caption = "Support SpellNumber"
        .DisplayGridlines = False
        .DisplayHeadings = False
        .DisplayWorkbookTabs = False
        .DisplayHorizontalScrollBar = False
        .DisplayVerticalScrollBar = False
        .Zoom = 90
        .WindowState = xlNormal
        .Width = 350
        .Height = 490
    End With
    popup.Saved = True
End Sub

Private Function PopupIsOpen() As Boolean
    Dim book As Workbook
    If popup Is Nothing Then Exit Function

    For Each book In Application.Workbooks
        If book Is popup Then
            PopupIsOpen = True
            Exit Function
        End If
    Next book
End Function

Private Function CurrentSlot(ByVal moment As Date) As Long
    Dim localHour As Long
    localHour = Hour(moment)
    If localHour >= MorningHour And localHour < MorningHour + SlotHours Then
        CurrentSlot = 1
    ElseIf localHour >= AfternoonHour And localHour < AfternoonHour + SlotHours Then
        CurrentSlot = 2
    End If
End Function

Private Function SlotWasShown(ByVal slot As Long, ByVal day As Date) As Boolean
    If shownOn(slot) = day Then
        SlotWasShown = True
        Exit Function
    End If

    On Error Resume Next
    SlotWasShown = GetSetting(SettingsApp, SettingsSection, CStr(slot), "") = DayKey(day)
End Function

Private Function DayKey(ByVal day As Date) As String
    DayKey = Format$(day, "yyyymmdd")
End Function

Private Function TimerProcedure() As String
    TimerProcedure = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!SpellNumberDonationTimer"
End Function

Private Sub ScheduleReminder(ByVal allowCatchUp As Boolean)
    Dim moment As Date
    Dim today As Date
    Dim nextTime As Date
    Dim slot As Long

    moment = Now
    today = DateValue(moment)
    nextTime = today + TimeSerial(MorningHour, 0, 0)
    If nextTime <= moment Then nextTime = today + TimeSerial(AfternoonHour, 0, 0)
    If nextTime <= moment Then nextTime = today + 1 + TimeSerial(MorningHour, 0, 0)

    If allowCatchUp Then
        slot = CurrentSlot(moment)
        If slot > 0 Then
            If Not SlotWasShown(slot, today) Then nextTime = DateAdd("s", 5, moment)
        End If
    End If

    On Error GoTo SchedulingFailed
    Application.OnTime EarliestTime:=nextTime, Procedure:=TimerProcedure()
    scheduledAt = nextTime
    Exit Sub

SchedulingFailed:
    scheduledAt = 0
End Sub

Private Sub CancelScheduledReminder()
    If scheduledAt = 0 Then Exit Sub
    On Error Resume Next
    Application.OnTime EarliestTime:=scheduledAt, Procedure:=TimerProcedure(), Schedule:=False
    scheduledAt = 0
End Sub
