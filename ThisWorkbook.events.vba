Option Explicit

Private Sub Workbook_Open()
    StartSpellNumberDonationReminders
End Sub

Private Sub Workbook_AddinInstall()
    StartSpellNumberDonationReminders
End Sub

Private Sub Workbook_AddinUninstall()
    StopSpellNumberDonationReminders
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    StopSpellNumberDonationReminders
End Sub
