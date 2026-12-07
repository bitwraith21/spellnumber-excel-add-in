Attribute VB_Name = "SpellNumberFunctions"
Option Explicit

' Converts a number to English words with optional text and a cents fraction.
Public Function SpellNumber(ByVal Amount As Variant, _
                            Optional ByVal Text As String = "", _
                            Optional ByVal IncludeCents As Boolean = True, _
                            Optional ByVal FormatOption As Double = 1) As Variant
    Const WholeLimit As Double = 1000000000000000#
    Dim value As Variant
    Dim source As Range
    Dim magnitude As Double
    Dim roundedAmount As Double
    Dim cents As String
    Dim words As String
    Dim labelText As String
    Dim fraction As String

    If IsObject(Amount) Then
        If Not TypeOf Amount Is Excel.Range Then
            SpellNumber = CVErr(xlErrValue)
            Exit Function
        End If
        Set source = Amount
        If source.CountLarge <> 1 Then
            SpellNumber = CVErr(xlErrValue)
            Exit Function
        End If
        value = source.Value2
    Else
        value = Amount
    End If

    Select Case VarType(value)
        Case vbError
            SpellNumber = value
            Exit Function
        Case vbEmpty
            SpellNumber = vbNullString
            Exit Function
        Case vbString
            If Len(value) = 0 Then
                SpellNumber = vbNullString
            Else
                SpellNumber = CVErr(xlErrValue)
            End If
            Exit Function
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            magnitude = Abs(CDbl(value))
            If magnitude >= WholeLimit Then
                SpellNumber = CVErr(xlErrNum)
                Exit Function
            End If
        Case Else
            SpellNumber = CVErr(xlErrValue)
            Exit Function
    End Select

    ' Use Excel's ROUND to round half cents away from zero on Windows and Mac.
    roundedAmount = Application.WorksheetFunction.Round(magnitude, 2)
    If roundedAmount >= WholeLimit Then
        SpellNumber = CVErr(xlErrNum)
        Exit Function
    End If

    ' Read the last two digits without subtracting a large whole amount.
    cents = Right$(Format$(roundedAmount, "0.00"), 2)
    words = WholeNumberWords(Format$(Fix(roundedAmount), "0"))
    If value < 0 And roundedAmount > 0 Then words = "Negative " & words
    labelText = Trim$(Text)
    If Len(labelText) > 0 Then labelText = " " & labelText

    If IncludeCents And cents <> "00" Then
        fraction = " & " & cents & "/100"
    End If

    Select Case FormatOption
        Case 1
            SpellNumber = words & labelText & fraction
        Case 2
            SpellNumber = words & fraction & labelText
        Case Else
            SpellNumber = CVErr(xlErrValue)
    End Select
End Function

Private Function WholeNumberWords(ByVal digits As String) As String
    Dim scales As Variant
    Dim scaleIndex As Long
    Dim startAt As Long
    Dim group As Long
    Dim groupWords As String
    Dim words As String

    scales = Array("", " Thousand", " Million", " Billion", " Trillion")
    Do While Len(digits) > 0
        startAt = Len(digits) - 2
        If startAt < 1 Then startAt = 1
        group = CLng(Mid$(digits, startAt))
        If group > 0 Then
            groupWords = GroupNumberWords(group) & scales(scaleIndex)
            If Len(words) > 0 Then groupWords = groupWords & " " & words
            words = groupWords
        End If
        digits = Left$(digits, startAt - 1)
        scaleIndex = scaleIndex + 1
    Loop

    If Len(words) = 0 Then words = "Zero"
    WholeNumberWords = words
End Function

Private Function GroupNumberWords(ByVal number As Long) As String
    Dim units As Variant
    Dim tens As Variant
    Dim remainder As Long
    Dim words As String

    units = Array("", "One", "Two", "Three", "Four", "Five", "Six", "Seven", _
                  "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", _
                  "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen")
    tens = Array("", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", _
                 "Seventy", "Eighty", "Ninety")

    If number >= 100 Then words = units(number \ 100) & " Hundred "
    remainder = number Mod 100
    If remainder < 20 Then
        words = words & units(remainder)
    Else
        words = words & tens(remainder \ 10) & " " & units(remainder Mod 10)
    End If
    GroupNumberWords = RTrim$(words)
End Function
