Attribute VB_Name = "mOptimize"
Option Explicit


Sub Optimize()
''Attribute Optimize.VB_ProcData.VB_Invoke_Func = " \n14"

   Dim mxTime, x, y, z, Meth
   Dim mxKykl As Integer
   Dim D%, Min%, Max%, Hy%, Sz%, NB%, H%, Grp$, Sx%, HH%
   Dim nNB%, oNB%, DD%, OK%, sID%, Ver%, Hor%
   Dim xAR() As Boolean, YN As Boolean, xAR2() As Boolean
   Dim aFrqs(), AN()
   Dim oFactor, oPeaks, gFactor, oPeaksS, gSumStd
   Dim oSumStd, Cost, nFactor, nPeaksS, SumStd, nPeaks
   Dim OrderB(), OrderK(), pAR()
   Dim Mx1%, Eq1%, eID%, Response, Std1
   Dim OrderV() As Long, bSZ As Long, vSZ As Long
   Dim KY%, mxKY%
   Dim sIter

   tim0 = GetTickCount

      

   ReadData
   Call SpinnerChange

   ReDim SxFactor(1 To B)
   ReDim OrderB(1 To B)
   ReDim OrderV(1 To V)
   ReDim OrderK(1 To K)

   scrOF

   '//Copy Original design
   MyDesign = oSht1.Range("B8").Resize(B, K).value

   '//Clear Areas
   Range("A7:IV64000").Select
   Selection.ClearContents
   Range("A1").Select

   oSht3.Select
   Cells.Select
   Selection.ClearContents
   Range("A1").Select
   oSht1.Select

   'Display Titles
   Call DisplayTitles(1)

   'Restore design
   oSht1.Range("B8").Resize(B, K).value = MyDesign
   Call ReOrganizeDesign(V, K, B)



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


   MyDesign = oSht1.Range("B8").Resize(B, K).value
   MyBestDes = MyDesign
   oSht3.Range("A1").Resize(B, K).value = MyBestDes

   sID = 0
   If TotHyp > 0 Then Call FixSetsToComply(sID)


   MyDesign = oSht1.Range("B8").Resize(B, K).value
   MyBestDes = MyDesign
   Call MakeVxV(aVxV, aFrqs)
   Call MakeBxB(aBxB, BxB)


   'Calculate Original Factors
   ReDim Rz(5, 12) As Double
   ReDim aNxN(1, 1)

   Call CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
   Call StoreFactors(Rz)

   Std1 = Rz(1, 2)
   Call CalculateCostB(oFactor)

   Rz(0, 2) = dhStandardDeviation(aFrqs)
   Rz(0, 0) = oFactor

   oSht1.Range("O2") = Rz(0, 0)
   gFactor = oFactor


   Rz(1, 8) = oFactor
   Rz(3, 8) = oFactor
   Rz(5, 11) = oFactor
   Rz(5, 12) = oFactor
   gSumStd = Rz(3, 2)

   oSht1.Range("O3").Select
   Selection.Interior.ColorIndex = 3
   oSht1.Range("Q3").Select
   Selection.Interior.ColorIndex = 3

   Call DisplayGlobalFactors(Rz)

   'oSht1.Range("L2") = 1
   Iter = 1

Opt1:
   'Status Bar
   Call StatusBar(1)

   'Read if Revised Intervals
   mxIter = oSht1.Range("K3")
   mxKY = oSht1.Range("L3")


   'Clear Output Area
   Range("cOutput").Select
   Selection.ClearContents
   Range("A1").Select

   'Calculate Original Factors
   ReDim Rz(5, 12) As Double
   ReDim aNxN(1, 1)


   sID = 0
   Call FixSetsToComply(sID)
   Call MakeVxV(aVxV, aFrqs)
   Call MakeBxB(aBxB, BxB)

   Call CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
   Call StoreFactors(Rz)
   Call CalculateCostB(oFactor)


   Rz(0, 2) = dhStandardDeviation(aFrqs)
   Rz(0, 0) = oFactor

   If gFactor = 0 Then
      gFactor = oFactor
      Rz(3, 8) = gFactor
      gSumStd = Rz(3, 2)
      Rz(5, 12) = gFactor
   End If


   Rz(5, 11) = oFactor
   Rz(1, 8) = oFactor
   Rz(3, 8) = gFactor

   'Define which Factor(s) to use
   oSumStd = Rz(3, 2)
   oPeaks = Rz(3, 4)
   oPeaksS = Rz(3, 7)


   'Display Results
   oSht1.Select
   Call DisplayLocalFactors(Rz)
   Call DisplayGlobalFactors(Rz)

   oSht1.Range("O3").Interior.ColorIndex = 3
   oSht1.Range("Q3").Interior.ColorIndex = 3


   If gFactor < oFactor Then
      oSht1.Range("Q3").Select
      Selection.Interior.ColorIndex = 40
   End If

   OK = 0


   'oSht1.Range("J6") = ""
   'oSht1.Range("K6") = ""



   'Call ShowMatchArray

   scrON

   Dim DivF
   DivF = 1.3


   Do

      GoTo ZZ1
      If oSht1.Range("O3") < oSht1.Range("o2") Then
         x = oSht1.Range("o3")
         y = oSht1.Range("o2")
         If x > 0 Then
            z = 1 / (x / y) - 1
         Else: z = 0
         End If

         oSht1.Range("T6") = z
      Else
         oSht1.Range("T6") = 0
      End If
ZZ1:


      'mxIter = oSht1.Range("K3")
      oSht1.Range("O3") = oFactor

      ReDim ndx(B)
      Call NdxShellSort(SxFactor, ndx(), B, True)

      bSZ = Int(Rnd * (B / DivF) + 1)


      For D = 1 To bSZ
ZZZ:          ReDim xAR2(V)
         Ver = ndx(D)

         'If Ver < 17 Then D = D + 1: GoTo ZZZ   '<===

         Cost = SxFactor(Ver)

         For H = 1 To K
            NB = MyDesign(Ver, H)
            xAR2(NB) = True
         Next

         ReDim OrderV(V)
         Call NdxShellSort(VxV, OrderV(), V, False)


         If sIter Mod 100 = 0 Then
            Call DisplayTime(sIter)
         End If

         Iter = Iter + 1
         sIter = sIter + 1

         Range("cTrials") = sIter
         If Iter > mxIter Then Exit Do


         z = 1
         Hor = Int(Rnd * K + 1)


Loop2:


         oNB = MyDesign(Ver, Hor)

         vSZ = Int(Rnd * (V / DivF) + 1)
         For HH = 1 To vSZ
            nNB = OrderV(HH)


            If xAR2(nNB) = False Then
               MyDesign(Ver, Hor) = nNB
               YN = True

               If TotHyp = "None" Then
                  TotHyp = 0
               End If

               If TotHyp > 0 Then Call TestIfSetOKhyp(Ver, YN)

               If YN = False Then GoTo Loop5:

               Call SxOfSetVer(Ver, Sx, Mx1, Eq1)


               DoEvents

               If Sx <= Cost Then
                  oSht1.Range("M3") = Iter
                  oSht1.Range("cTrials") = sIter

                  'Range("cTrials") = Iter

                  sID = 0
                  Call MakeVxV(aVxV, aFrqs)
                  Call MakeBxB(aBxB, BxB)
                  Call CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
                  Call StoreFactors(Rz)

                  nFactor = 0

                  Call CalculateCostB(nFactor)


                  Rz(0, 1) = nFactor


                  If nFactor <= oFactor Then
                     OK = OK + 1
                     oFactor = nFactor
                     nPeaks = Rz(3, 4)
                     nPeaksS = Rz(3, 7)
                     SumStd = Rz(3, 2)
                     xAR2(oNB) = False
                     xAR2(nNB) = True

                     oSht1.Range("N3") = OK
                     oSht1.Range("B8").Resize(B, K).value = MyDesign
                     oSht1.Range("O3") = oFactor
                     Call DisplayLocalFactors(Rz)

                     'Call ShowMatchArray


                     If nFactor <= gFactor Then
                        'oSht1.Cells(8, K + 5).Resize(5, 7).value = RZ
                        If Rz(1, 2) > Std1 And nPeaksS < oPeaksS Then GoTo Jump33:
                        If Rz(1, 3) = Rz(1, 5) Or Rz(2, 3) = Rz(2, 5) Then GoTo Jump33:

                        'If RZ(1, 2) > Std1 And oFactor > gFactor Then GoTo Jump33:
                        'If oFactor > gFactor And nPeaksS > oPeaksS Then GoTo Jump33:




                        oSht1.Range("O3").Interior.ColorIndex = 40
                        oSht1.Range("Q3").Interior.ColorIndex = 3
                        Call DisplayLocalFactors(Rz)


                        If nFactor < gFactor Then
                           MyDesign = oSht1.Range("B8").Resize(B, K).value
                           MyBestDes = MyDesign
                           oSht3.Range("A1").Resize(B, K).value = MyDesign
                           gFactor = oFactor
                           oSht1.Range("Q3") = gFactor
                        End If

                        Std1 = Rz(1, 2)
                        oPeaksS = nPeaksS
                        oSumStd = SumStd
                        oPeaks = nPeaks
                        oFactor = nFactor

                        Rz(2, 10) = z


Jump33:
                     End If


                     oPeaksS = nPeaksS
                     GoTo Loop3
                  Else
                     MyDesign(Ver, Hor) = oNB
                     xAR2(nNB) = False
                     xAR2(oNB) = True
                  End If

               Else
Loop5:
                  MyDesign(Ver, Hor) = oNB
                  xAR2(nNB) = False
                  xAR2(oNB) = True
               End If
            End If

         Next HH
Loop6:

         z = z + 1
         If z >= 2 Then GoTo Loop3

         GoTo Loop2

Loop3:


      Next D



      If sIter Mod 100 = 0 Then Call DisplayTime(sIter)



      Call SortDesign

      If oFactor <= gFactor Then
         MyDesign = oSht1.Range("B8").Resize(B, K).value
         MyBestDes = MyDesign
         oSht3.Range("A1").Resize(B, K).value = MyDesign
         'gFactor = oFactor
      End If

      oSht1.Range("B8").Resize(B, K).value = MyBestDes

   Loop Until Iter > mxIter



   Call DisplayTime(sIter)

   'oSht1.Range("K6") = sIter


   Call StatusBar(0)

   Beep

   oSht1.Select
   oSht1.Range("B8").Resize(B, K).value = MyBestDes
   MyDesign = oSht1.Range("B8").Resize(B, K).value
   Call SortDesign
   Call MakeVxV(aVxV, aFrqs)
   Call MakeBxB(aBxB, BxB)
   Call CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
   Call StoreFactors(Rz)


   oFactor = 0
   For D = 1 To B
      Call SxOfSetVer(D, Sx, Mx1, Eq1)
      oFactor = oFactor + Sx
   Next
   oFactor = oFactor + Rz(1, 2)


   Rz(1, 8) = oFactor
   Rz(3, 8) = gFactor
   MyDesign = oSht1.Range("B8").Resize(B, K).value


   DisplayGlobalFactors (Rz)

   oSht1.Range("Q3") = gFactor
   oSht1.Range("O3").Select
   Selection.Interior.ColorIndex = 3
   oSht1.Range("Q3").Select
   Selection.Interior.ColorIndex = 3
   oSht1.Range("O2") = gFactor


   KY = KY + 1
   If KY = mxKY Then Exit Sub


   Iter = 0
   OK = 0

   MyDesign = oSht1.Range("B8").Resize(B, K).value

   ReDim Rz(5, 12) As Double

   Call SwapMethod(Meth, xAR, Rz())
   Call SwapMethod(Meth, xAR, Rz())

   OK = 0

   GoTo Opt1:


   Exit Sub

Err02:      'Error on Hypotheses
   'Display Message and End Program

   eID = 3
   Beep
   Call DisplayErrors(eID, Response)
   End

Err08:
   eID = 0
   Beep
   Call DisplayErrors(eID, Response)
   'Resume Next
   End

End Sub




Sub NewDesign()
   Dim D%, H%, NB%
   Dim Min, Max, Grp$
   Dim Sz
   Dim oFactor

   scrOF

   ReadData


   '//Clear Areas
   Range("A7:IV64000").Select
   Selection.ClearContents
   Range("A1").Select

   oSht3.Select
   Range("A1:HZ64000").Select
   Selection.ClearContents
   Range("A1").Select
   oSht1.Select

   'Display Titles
   Call DisplayTitles(1)

   'Restore design
   'oSht1.Range("B8").Resize(B, K).value = MyDesign
   Call ReOrganizeDesign(V, K, B)
   MyDesign = oSht1.Range("B8").Resize(B, K).value



   'Count Hypotheses
   TotHyp = 0
   For D = 1 To 9999
      Min = oSht2.Cells(3 + D, 2)
      Max = oSht2.Cells(3 + D, 3)
      Grp = oSht2.Cells(3 + D, 4)
      If Grp = "" Then TotHyp = D - 1: Exit For
   Next D
   If TotHyp > 0 Then ReDim aHyp(TotHyp, V + 3)
   oSht1.Range("I5") = TotHyp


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


   oSht1.Range("B8").Resize(B, K).value = MyDesign
   oSht3.Range("A1").Resize(B, K).value = MyDesign



   scrON

   Exit Sub

Err02:

End Sub


