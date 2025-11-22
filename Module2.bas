Attribute VB_Name = "Module2"
Option Explicit


Public Sub SpinnerChange()
   Dim C1, C2, C3, Eq1, Eq2, mTplets, I%, Rz, Rz2
   Dim One

   ReadData
   On Error Resume Next


Recalc:

   C1 = Application.WorksheetFunction.Combin(V, T)
   C2 = Application.WorksheetFunction.Combin(M - 1, T - 1)
   C3 = Application.WorksheetFunction.Combin(K, T)
   If T > M Then
      M = T:
      oSht1.Range("D3") = M
      GoTo Recalc
   End If

   If T > K Then
      T = K
      oSht1.Range("C3") = T
      GoTo Recalc
   End If

   mTplets = Application.WorksheetFunction.Combin(V, M)
   Eq1 = Int(C1 * (V - M + 1) / (C2 * (V - T + 1) * C3) * L + 0.5)
   Eq2 = 0
   For I = T To M
      C1 = Application.WorksheetFunction.Combin(K, I)
      C2 = Application.WorksheetFunction.Combin(V - K, M - I)
      Eq2 = Eq2 + (C1 * C2)
   Next
   Rz = Eq1
   Rz2 = C1 / Eq2

   If Rz2 > Rz Then Rz = Rz2

   Cells(3, 8) = mTplets
   Cells(3, 10) = Rz
   Cells(4, 8) = Eq2

   Range("cCover") = ""
   Range("cUnCover") = ""
   Range("cCvP") = ""
   Range("cUnCvP") = ""


   Calculate


End Sub


Public Sub DisplayTime(sIter)
   Dim x, pCol, cOK$
   Dim Percent, Sz, Bar
   Static fY As Boolean


   If sIter < 100 Then fY = False

   'oSht1.Range("K6") = Iter

   x = GetTickCount

   Range("cTime") = (x - tim0) / 84000 / 1000


   Percent = (sIter / TotalLoops)
   If Percent > 1 Then Percent = 1

   oSht1.Range("cPerc") = Format(Percent, "0.00%")

   Bar = ""
   Sz = Int((17 * Percent) + 0.5)

   For x = 1 To Sz
      Bar = Bar & Chr(103)
   Next

   oSht1.Range("cProg") = Bar

   If fY = False Then
      cOK = "030507091011121416182122232425262930313233414243444546505354"

      x = Len(cOK) \ 2
      x = Int(Rnd * x + 1)
      pCol = CInt(Mid(cOK, x * 2 - 1, 2))

      oSht1.Range("cProg").Select
      With Selection.Font
         .Name = "Webdings"
         .FontStyle = "Regular"
         .Size = 10
         .Strikethrough = False
         .Superscript = False
         .Subscript = False
         .OutlineFont = False
         .Shadow = False
         .Underline = xlUnderlineStyleNone
         .ColorIndex = pCol
      End With
      fY = True

   End If

   oSht1.Range("a1").Select

End Sub


Sub Check_Results()
   Dim Message, Title, Default, MyValue
   Dim Wr$, p%, Pold%, H%, MyPos%, NB%, c%, D%, Sx%, Gr$, Sz%
   Dim YesNo As Boolean, SmSx As Long, RA$, DD, Min%, Max%
   Dim sID%, Meth, MxSx, SmSx1, SmSx2
   Dim Style, Help, Ctxt
   Dim aSx(), x



   ReadData
   Call StatusBar(1)
   scrOF

   oSht1.Select
   x = Application.Combin(V, M)


   MyDesign = oSht1.Range("B8").Resize(B, K).value
   oSht1.Range(Cells(8, K + 3), Cells(B + 7 + 1, K + 90)).ClearContents
   ReDim MyBestDes(K)


   Wr$ = Chr(10) & Chr(13)

   Message = "OPTIONS: " & Wr$ & Wr$
   Message = Message & "1.  Enter  999 for Full Design Test" & Wr$
   Message = Message & "2.  Enter  any value of tickets >99 to test for..." & Wr$
   Message = Message & "3.  Enter  your numbers separated by a comma " & Wr$ & "     between 1 and " & Str(V) & Wr$
   Message = Message & "4.  Click OK for the computer to generate a random             ticket" & Wr$

   Title = "Test Design vs Results"
   Default = 10000
   If x < Default Then Default = "999"
   MyValue = InputBox(Message, Title, Default)




   If MyValue = "" Then
      Meth = 0:
      Call StatusBar(0)
      Exit Sub
   End If

   '.SetFocus



   If MyValue = "999" Then Meth = 1

   If IsNumeric(MyValue) Then
      On Error Resume Next
      p = Application.WorksheetFunction.Find(",", MyValue)
      If p > 0 Then
         ReDim Test(V) As Boolean
         MyValue = MyValue & ","
         Pold = 1
         For H = 1 To Len(MyValue)
            MyPos = InStr(H, MyValue, ",")
            If MyPos = H Then
               NB = Val(Mid(MyValue, Pold, MyPos - 1))
               If NB < 0 Or NB > V Then GoTo Err01
               Test(NB) = True
               Pold = MyPos + 1
            End If
         Next
         Meth = 0
         GoTo Alg1_1:
      End If

      If MyValue = 999 Then Meth = 999: GoTo Alg1_1:
      Meth = CLng(MyValue)


   Else
      If MyValue = "" Then Meth = 1

   End If


Alg1_1:

   '// Initialize
   ReDim VxB(V, B) As Boolean
   For D = 1 To B
      For H = 1 To K
         NB = MyDesign(D, H)
         VxB(NB, D) = True
      Next
   Next

   ReDim varArr(2, 0 To M)



   Dim nTik
   GoSub StoreHyp:

   Select Case Meth
   Case 0
      For DD = 1 To 1
         MxSx = 0
         For H = 1 To B
            Sx = 0
            For D = 1 To V
               If Test(D) = True And VxB(D, H) = True Then
                  Sx = Sx + 1
               End If
            Next
            varArr(1, Sx) = varArr(1, Sx) + 1
            If Sx > MxSx Then MxSx = Sx
         Next
         If MxSx >= T Then varArr(2, MxSx) = varArr(2, MxSx) + 1
      Next



   Case 1
      nTik = 1
      GoTo Alg1_2:

   Case 999

      Dim iV&, iK&
      iV = V
      iK = M
      Call MakeCobinations(1, iV, 1, iK)
      x = 0

   Case Else
      nTik = CLng(MyValue)

Alg1_2:

      For DD = 1 To nTik
         ReDim Test(1 To V) As Boolean
         For H = 1 To M
            Do
               NB = Int(Rnd * V + 1)
            Loop Until Test(NB) = False
            Test(NB) = True
         Next

         ReDim aSx(1 To B)
         MxSx = 0
         For H = 1 To B
            Sx = 0
            For D = 1 To V
               If Test(D) = True And VxB(D, H) = True Then
                  Sx = Sx + 1
               End If
            Next
            aSx(H) = Sx
            varArr(1, Sx) = varArr(1, Sx) + 1
            If Sx > MxSx Then MxSx = Sx
         Next

         Sx = 0
         If L > 1 Then
            For H = 1 To B
               If aSx(H) >= T Then Sx = Sx + 1
            Next
            If Sx >= L Then varArr(2, MxSx) = varArr(2, MxSx) + 1
         Else
            If MxSx >= T Then varArr(2, MxSx) = varArr(2, MxSx) + 1
         End If


      Next

   End Select


   '/ Display Message with results
   Message = ""

   Message = Message & "When Results Are From:" & Wr$ & Wr$
   Dim Stc$, Perc
   If nTik = 1 Then
      For H = 1 To V
         If Test(H) = True Then
            Stc = Stc & Str$(H) & ", "
         End If
      Next
      Message = Message & Stc & Wr$ & Wr$
   Else
      Message = Message & Str(nTik) & " Random Tickets" & Wr$ & Wr$
   End If

   Message = Message & "This Design Scores:" & Wr$ & Wr$
   Stc = ""

   SmSx1 = 0
   SmSx2 = 0
   For D = 0 To M
      SmSx1 = SmSx1 + varArr(1, D)
      SmSx2 = SmSx2 + varArr(2, D)
   Next

   MxSx = 0
   For D = 0 To M
      Perc = (varArr(1, D) / SmSx1) * 100
      Stc = Stc & Str(D) & " =  " & Str(varArr(1, D))
      If D >= T Then
         MxSx = MxSx + varArr(2, D)
         Stc = Stc & "                " & Str(varArr(2, D))
      End If
      Stc = Stc & Wr$
   Next
   Message = Message & Stc
   Message = Message & "----------------------------------------" & Wr$
   Message = Message & "                           " & Str(MxSx)


   If nTik = 1 Then
      Title = "Tally of one Random  Result"
   Else
      Title = "Tally of " & Str(nTik) & "  Random  Tickets"
   End If

   Call StatusBar(0)


   Style = vbOKOnly
   'Response = MsgBox(Message, Style, Title, Help, Ctxt)


   Call DisplayCover(MyValue, MxSx)


   Exit Sub

   '======================================================
StoreHyp:
   For D = 1 To 9999
      Min = oSht2.Cells(3 + D, 2)
      Max = oSht2.Cells(3 + D, 3)
      Gr = oSht2.Cells(3 + D, 4)
      If Gr = "" Then TotHyp = D - 1: Exit For
   Next D

   'TotHyp = Hy
   ReDim aHyp(TotHyp, V + 3)

   For D = 1 To TotHyp
      Min = oSht2.Cells(3 + D, 2)
      Max = oSht2.Cells(3 + D, 3)
      Gr = oSht2.Cells(3 + D, 4)
      aHyp(D, V + 1) = Min
      aHyp(D, V + 2) = Max
      Sz = Len(Gr) / 2
      For H = 1 To Sz
         NB = Val(Mid(Gr, H * 2 - 1, 2))
         aHyp(D, NB) = 1
      Next
   Next D
   Return


Err01:

   eID = 4
   Beep
   Call DisplayErrors(eID, Response)
   End

End Sub


Public Sub GoToInstructions()
   Sheets("Instructions").Select
End Sub

Public Sub GoToVersion()
   Sheets("Version").Select
End Sub


