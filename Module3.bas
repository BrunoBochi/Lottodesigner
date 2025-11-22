Attribute VB_Name = "Module3"
Option Explicit


Sub BuiltSetsToComply()
Attribute BuiltSetsToComply.VB_Description = "Macro recorded 4/7/2003 by  "
Attribute BuiltSetsToComply.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim D%, Min, Max, Grp$, Sz, H%, NB%


   Call ReadData

   'Count Hypotheses
   TotHyp = 0
   For D = 1 To MAX_B
      Min = oSht2.Cells(3 + D, 2)
      Max = oSht2.Cells(3 + D, 3)
      Grp = oSht2.Cells(3 + D, 4)
      If Grp = "" Then TotHyp = D - 1: Exit For
   Next D
   If TotHyp > 0 Then ReDim aHyp(TotHyp, V + 3)

   If TotHyp > 0 Then
      Range("cFilters") = TotHyp
   Else
      Range("cFilters") = "None"
   End If


   On Error GoTo Err02:   ' Error on hypotheses
   For D = 1 To TotHyp
      Min = oSht2.Cells(3 + D, 2)
      Max = oSht2.Cells(3 + D, 3)
      If Min < 0 Or Min > K Then GoTo Err02
      If Max < 0 Or Max > K Then GoTo Err02

      Grp = oSht2.Cells(3 + D, 4)
      aHyp(D, V + 1) = Min
      aHyp(D, V + 2) = Max
      Sz = Len(Grp) \ 2
      For H = 1 To Sz
         NB = Val(Mid(Grp, H * 2 - 1, 2))
         If NB < 0 Or NB > V Then GoTo Err02
         aHyp(D, NB) = 1
      Next
   Next D
   On Error GoTo 0




   Exit Sub

Err02:

End Sub


Public Sub DisplayCover(lIN, lOUT)
   Dim x, y

   On Error Resume Next

   y = oSht1.Range("G3")
   If lIN = 999 Then lIN = y
   x = Int(lOUT * y / lIN)

   Range("cCover") = x
   Range("cUnCover") = y - x
   Range("cCvP") = x / y
   Range("cUnCvP") = 1 - (x / y)



End Sub


Public Sub HasExpired(Answer)
   Dim eDay
   Dim z
   Answer = False


   eDay = DateValue("5/15/2010")
   z = DateDiff("d", Now, eDay)

   If z < 0 Then
      RetVals = MsgBox("This version has expired." & vbNewLine & "" & vbNewLine & "Please visit my web site for a new version" & vbNewLine & "or email me at  tli99@hotmail.com" & vbNewLine & "" & vbNewLine & "Thank you..." & vbNewLine & "" & vbNewLine & "Nick Koutras", 48, "This Version has expired...")
      Select Case RetVals
      Case 1:
         Answer = True
         Exit Sub   'OK
      End Select
   End If

End Sub
