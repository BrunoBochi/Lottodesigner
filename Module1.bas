Attribute VB_Name = "Module1"
Option Explicit

Public Const Flags = True
'Public Const Flags = False

Public oSht1, oSht2, oSht3, oSht4, oSht5, oSht6
Public MyDesign(), aHyp(), MyBestDes(), SxFactor()
Public aVxV(), aBxB(), aNxN(), BxB(), VxV(), aFrqs()
Public ndx() As Long
Public Rz() As Double
Public VxB() As Boolean

Public V, K, T, M, B, L
Public mxKY, mxIter, TotalLoops, Iter
Public TotHyp, Cost, Path, ComboIndex, tim0
Public eID%, Response, RetVals


Public Const Pos1 = 8
Public Const Method = 1
Public Const NameVer = "Lotto Designer v1.02"
Public Const APPNAME0 As String = "Lotto Designer v1.02"
Public Const APPNAME1 As String = "Lotto Designer v1.02"
Public Const APPNAME2 As String = "Lotto Designer v1.02   < Add-In functions >"
Public Const AppName = "LottoDesignerXL"
Public Const AppVers = "v1.02 B 07"

Public varArr()
Public inArr()

Public Const MAX_V = 99
Public Const MAX_K = 50
Public Const MAX_T = 50
Public Const MAX_M = 50
Public Const MAX_B = 1000
Public Const MAX_L = 20

Public Declare Function GetTickCount Lib "kernel32" () As Long



Sub Auto_Open()
   Dim z$
   Dim Rz As Boolean

   Worksheets("Data").Visible = xlVeryHidden
   Worksheets("VH").Visible = xlVeryHidden
   Worksheets("Compare").Visible = xlVeryHidden
   'Worksheets("Best").Visible = xlVeryHidden

   'Worksheets("Data").Visible = True
   'Worksheets("VH").Visible = True
   Worksheets("Best").Visible = True

   Call Test(Rz)
   Call GetTestResults(varArr())


   'Write to an Encrypted File Values

   'If varArr(0) = False Then
   '    Call mTerminate
   'End If

   Call CreateMenu
   Call CreateWorkDirectories

   Worksheets("Introduction").Select


End Sub


Sub Auto_Close()
   Application.DisplayAlerts = False

   Call DeleteMenu

End Sub


Sub DeleteMenu()
''Attribute DeleteMenu.VB_ProcData.VB_Invoke_Func = " \n14"
   On Error Resume Next
   CommandBars(1).Controls(NameVer).Delete
End Sub


Sub About()
''Attribute About.VB_ProcData.VB_Invoke_Func = " \n14"

   Load frmAbout1
   frmAbout1.Show

End Sub


Sub CreateMenu()
''Attribute CreateMenu.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim NewMenu As CommandBarPopup
   Dim NameVer
   Dim HelpMenu As CommandBarControl
   Dim MenuItem As CommandBarControl
   Dim SubMenuItem As CommandBarControl


   '   Delete the menu if it already exists
   Call DeleteMenu

   '   Find the Help Menu
   Set HelpMenu = CommandBars(1).FindControl(ID:=30010)


   '    Add the menu to the end
   Set NewMenu = CommandBars(1).Controls.Add _
                 (Type:=msoControlPopup, _
                  temporary:=True)
   With NewMenu
      .BeginGroup = True
      .Caption = APPNAME0        'NameVer
   End With


   '   Menu 1
   Set MenuItem = NewMenu.Controls.Add _
                  (Type:=msoControlPopup)
   With MenuItem
      .Caption = "&File Tools...      "
      .BeginGroup = True
   End With

   '   Menu 1.1 New Design
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "New Design"
      .FaceId = 18
      .OnAction = "Optimize"
   End With


   '   Menu 1.2 Load Design
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Load Design..."
      .FaceId = 23
      .OnAction = "LoadFile"
   End With

   '   Menu 1.3 Save
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Save"
      .FaceId = 3
      .OnAction = "SaveFile"
   End With

   '   Menu 1.4 Save As...
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Save As..."
      '.FaceId = 423
      .OnAction = "NotReady"
   End With

   '   Menu 1.5 Save Constraints
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Save Filters"
      .BeginGroup = True
      .FaceId = 1762
      .OnAction = "SaveConstraints"
   End With

   '   Menu 1.6 Load Constraints
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Load Filters..."
      .FaceId = 1791
      .OnAction = "LoadConstraints"
   End With

   '   Menu 1.7 Print Preview
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Print Preview"
      .BeginGroup = True
      .FaceId = 109
      .OnAction = "Preview"
   End With

   '   Menu 1.8 Print
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Print..."
      .FaceId = 4
      .OnAction = "PrintDesign"
   End With

   '   Menu 1.9 Copy to clipboard
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Copy To Clipboard"
      .FaceId = 1972
      .OnAction = "CopyToClipBoard"
   End With

   '=========================================================


   '   Menu 2  View Tools
   Set MenuItem = NewMenu.Controls.Add _
                  (Type:=msoControlPopup)
   With MenuItem
      .Caption = "&View Tools..."
      .BeginGroup = True
   End With

   '   Menu 2.1     Constraints
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Filters"
      '.BeginGroup = True
      .FaceId = 163
      .OnAction = "GoToConstraints"
   End With

   '   Menu 2.2     "Frequency of Filters"
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Frequency of Filters"
      '.BeginGroup = True
      .FaceId = 11
      .OnAction = "DisplayF_Frequency"
   End With

   '   Menu 2.3     Design Statistics
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Statistics of Design"
      .BeginGroup = True
      .FaceId = 433
      .OnAction = "NotReady"
   End With

   '   Menu 2.4     Frequency of Numbers
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Frequency of Numbers"
      '.BeginGroup = True
      .FaceId = 422
      .OnAction = "DisplayD_Frequency"
   End With



   '   Menu 2.5    Covering Space
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .BeginGroup = True
      .Caption = "Covering Space Graph"
      .FaceId = 420
      .OnAction = "NotReady"
   End With


   '===========================================================

   '   Menu 3   Tools
   Set MenuItem = NewMenu.Controls.Add _
                  (Type:=msoControlPopup)
   With MenuItem
      .Caption = "&Data Tools..."
      .BeginGroup = True
   End With

   '   Menu 3.1 Optimize
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Generate and Optimize"
      '.BeginGroup = True
      .FaceId = 2112
      .OnAction = "Optimize"
   End With

   '   Menu 3.2 Sort Ascending
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Sort Ascending"
      .BeginGroup = True
      .FaceId = 210
      .OnAction = "SortAsc"
   End With

   '   Menu 3.3 Sort Descending
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Sort Descending"
      '.BeginGroup = True
      .FaceId = 211
      .OnAction = "SortDesc"
   End With

   '   Menu 3.4 Complete Sort
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Complete Sort"
      '.BeginGroup = True
      .FaceId = 313
      .OnAction = "SortAll"
   End With

   '   Menu 3.5 Randomize Design
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Randomize Design"
      '.BeginGroup = True
      .FaceId = 1032
      .OnAction = "RandomizeDesign"
   End With


   '   Menu 3.6 Test Design
   Set SubMenuItem = MenuItem.Controls.Add _
                     (Type:=msoControlButton)
   With SubMenuItem
      .Caption = "Estimate Cover of Design"
      .BeginGroup = True
      .FaceId = 2128
      .OnAction = "Check_Results"
   End With


   '==================================================
   '   Menu 4
   Set MenuItem = NewMenu.Controls.Add _
                  (Type:=msoControlButton)
   With MenuItem
      .Caption = "&Help..."
      .BeginGroup = True
      .FaceId = 3278
      .OnAction = "NotReady"
   End With

   '   Menu 5
   Set MenuItem = NewMenu.Controls.Add _
                  (Type:=msoControlButton)
   With MenuItem
      .Caption = "&About Lotto Designer..."
      '.BeginGroup = True
      .FaceId = 49
      .OnAction = "About"
   End With




End Sub



Sub NotReady()

   RetVals = MsgBox("This option is not available" & vbNewLine & "in this build of Lotto DesignerXL" & vbNewLine & "" & vbNewLine & "Please visit our web site:" & vbNewLine & "" & vbNewLine & "www.LottoDesigner.150m.com" & vbNewLine & "" & vbNewLine & "for more information." & vbNewLine & "" & vbNewLine & "", 64, "Lotto DesignerXL    Version 1.02  Build 07")
   Select Case RetVals
   Case 1:   'OK
   End Select

End Sub



Sub ReadData()
''Attribute ReadData.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim eID%
   Dim Response

   Call SetSheets

   V = oSht1.Range("A3")
   K = oSht1.Range("B3")
   T = oSht1.Range("C3")
   M = oSht1.Range("D3")
   B = oSht1.Range("E3")
   L = oSht1.Range("F3")
   mxIter = oSht1.Range("K3")
   mxKY = oSht1.Range("L3")
   TotalLoops = mxKY * mxIter

   TotHyp = oSht1.Range("cFilters")
   If TotHyp = "None" Then TotHyp = 0



   Randomize Timer

   If V < 6 Or V > MAX_V Then
      eID = 31
      Call DisplayErrors(eID, Response)
   ElseIf K < 2 Or K > MAX_K Then
      eID = 32
      Call DisplayErrors(eID, Response)
   ElseIf T < 2 Or T > MAX_T Then
      eID = 33
      Call DisplayErrors(eID, Response)
   ElseIf M < 2 Or M > MAX_M Then
      eID = 34
      Call DisplayErrors(eID, Response)
   ElseIf B < 1 Or B > MAX_B Then
      eID = 35
      Call DisplayErrors(eID, Response)
   ElseIf L < 1 Or K > MAX_K Then
      eID = 36
      Call DisplayErrors(eID, Response)

   End If


   If Response = 1 Then End


End Sub




Sub CreateWorkDirectories()

   Dim Dir1

   On Error Resume Next

   Dir1 = ThisWorkbook.Path

   MkDir Dir1 & "\MyDesigns"
   MkDir Dir1 & "\MyFilters"

   On Error GoTo 0

End Sub


Sub DeleteConstraints()

   Call DisplayErrors(61, Response)

   If Response = 1 Then        ' User chose Yes.

      Sheets("Filters").Select
      Range("A4:EZ9999").Select
      Selection.ClearContents
      Range("A3").Select

      'Sheets("input").Select
      'Range("I5") = 0

   Else        ' User chose No.
      'MyString = "No"        ' Perform some action.

   End If


End Sub


Sub DisplayErrors(eID, Response)

   Dim Msg, Style, Title, Help, Ctxt, MyString
   Dim Wr$

   Wr$ = Chr(10) & Chr(13)


   Select Case eID

   Case 0
      Title = "Unforseen  Error..."
      Msg = "Some error took place" & Wr _
          & "Please correct them and try again"

      Style = vbCritical + vbDefaultButton2
      Help = "DEMO.HLP"
      Ctxt = 1000
      Response = MsgBox(Msg, Style, Title, Help, Ctxt)

   Case 1


      Title = "Error in your data..."
      Msg = "It seems that you have" & Wr _
          & "an error in your data" & Wr & Wr _
          & "Please correct them and try again"

      'Style = vbYesNo + vbCritical + vbDefaultButton2
      Style = vbCritical + vbDefaultButton2

      Help = "DEMO.HLP"
      Ctxt = 1000

      Response = MsgBox(Msg, Style, Title, Help, Ctxt)


   Case 2

      Title = "Error in your data..."
      Msg = "It seems that you have" & Wr _
          & "an error in your data" & Wr & Wr _
          & "Please correct them and try again"

      'Style = vbYesNo + vbCritical + vbDefaultButton2
      Style = vbCritical + vbDefaultButton2

      Help = "DEMO.HLP"
      Ctxt = 1000
      Response = MsgBox(Msg, Style, Title, Help, Ctxt)

      If Response = vbYes Then        ' User chose Yes.
         MyString = "Yes"        ' Perform some action.
      Else        ' User chose No.
         MyString = "No"        ' Perform some action.
      End If

   Case 3

      RetVals = MsgBox("Your Filters," & vbNewLine & "" & vbNewLine & "include Numbers that are outside of your" & vbNewLine & "Design's Parameters." & vbNewLine & "" & vbNewLine & "Alter your Filter's values to continue...", 16, "Change Your Filters...")
      Select Case RetVals
      Case 1:   'OK
      End Select



   Case 4

      Title = "Error in your data..."
      Msg = "It seems that you have" & Wr _
          & "an error in your Entered values" & Wr & Wr _
          & "Please try again"

      Style = vbCritical + vbDefaultButton2
      Help = ""
      Ctxt = 1000
      Response = MsgBox(Msg, Style, Title, Help, Ctxt)


   Case 31 To 36
      Title = "Error in your Parameters..."
      Msg = "It seems that you have" & Wr _
          & "entered a parameter outside" & Wr _
          & "of the limits of this Program" & Wr & Wr _
          & "Please correct and try again."

      'Style = vbYesNo + vbCritical + vbDefaultButton2
      Style = vbCritical + vbDefaultButton2

      Help = "DEMO.HLP"
      Ctxt = 1000
      Response = MsgBox(Msg, Style, Title, Help, Ctxt)

   Case 51
      Title = "Can not Randomize..."
      Msg = "When your Design includes Constraints" & Wr _
          & "it is not recommended to " & Wr _
          & "randomize your design since the" & Wr & Wr _
          & "constraints will alter."

      'Style = vbYesNo + vbCritical + vbDefaultButton2
      Style = vbCritical + vbDefaultButton2

      Help = "DEMO.HLP"
      Ctxt = 1000
      Response = MsgBox(Msg, Style, Title, Help, Ctxt)


   Case 61
      GoTo xxx:
      Title = "Delete Constraints..."
      Msg = "Are you sure you wand to      " & Wr _
          & "Delete All the Constraints?   " & Wr _

Style = vbYesNoCancel + vbDefaultButton2

      Help = "DEMO.HLP"
      Ctxt = 1000
      Response = MsgBox(Msg, Style, Title, Help, Ctxt)

xxx:
      Response = MsgBox("Are you sure you want to Delete All Filters?", 65, "Delete Filters...")
      Select Case RetVals
      Case 1:   'OK
      Case 2:   'Cancel
      End Select



   Case Else

   End Select

End Sub


Sub SaveFile()

   Dim fName As String
   Dim BxB()
   Dim oFactor

   ReadData

   MyDesign = oSht1.Range("B8").Resize(B, K).value

   GoTo XX1

   Call MakeVxV(aVxV, aFrqs)
   Call MakeBxB(aBxB, BxB)

   ReDim Rz(5, 12)
   ReDim AN(3, 10)
   ReDim aNxN(1, 1)

   Call CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
   Call StoreFactors(Rz)

   oFactor = 0
   Call CalculateCostB(oFactor)
   oFactor = oFactor + Rz(1, 2)
   oFactor = Int(oFactor + 0.5)

XX1:



   If L > 1 Then
      fName = "LD(" & Str(V) & "," & Str(K) & "," & Str(T) _
            & "," & Str(M) & ", " & "L=" & Str(L) & ") =" & Str(B) & " -" & Str(oFactor)

   Else
      fName = "LD(" & Str(V) & "," & Str(K) & "," & Str(T) _
            & "," & Str(M) & ") =" & Str(B) & " -" & Str(oFactor)
   End If


   If fName = "" Then fName = "Untitle.txt"

   Path = ThisWorkbook.Path & "\MyDesigns"
   ChDir Path

   oSht1.Select
   Range(Cells(8, 2), Cells(8 + B - 1, 2 + K - 1)).Select
   ChDir Path

   Selection.Copy
   Workbooks.Add
   ActiveSheet.Paste
   Application.CutCopyMode = False
   Application.DisplayAlerts = False
   'ChDir "C:\My Documents\Lotteries\Designs"
   If K < 11 Then
      ActiveWorkbook.SaveAs Filename:=Path & "\" & fName _
                          , FileFormat:=xlText, CreateBackup:=False
   Else
      ActiveWorkbook.SaveAs Filename:=Path & "\" & fName _
                          , FileFormat:=xlCSV, CreateBackup:=False
   End If

   ActiveWindow.Close

   Path = ThisWorkbook.Path
   ChDir Path
   Application.DisplayAlerts = True
   Range("A1").Select


End Sub



Sub LoadFile()


   Application.ScreenUpdating = False
   Application.DisplayAlerts = False

   ReadData
   Path = ThisWorkbook.Path
   ChDir Path

   oSht1.Range("B8").Select
   Path = ThisWorkbook.Path & "\MyDesigns"
   ChDir Path

   On Error GoTo ErrMsg:
   '\ display open file dialog and copy to new (temporary workbook)
   If Application.Dialogs(xlDialogOpen).Show("*.txt") Then
      ActiveSheet.UsedRange.Select        '\ select imported text in temporary workbook
      Selection.Copy        '\ copy to clipboard
      MyDesign = Selection

      V = Application.WorksheetFunction.Max(MyDesign)
      K = Selection.Columns.Count
      B = Selection.Rows.Count
      ActiveWorkbook.Close        '\ close temporary workbook
      ActiveSheet.Paste        '\ paste text into your workbook
   End If


   oSht1.Range("A3") = V
   oSht1.Range("B3") = K
   oSht1.Range("C3") = T
   oSht1.Range("D3") = M
   oSht1.Range("E3") = B

   Exit Sub

ErrMsg:

   Exit Sub

End Sub



Sub SaveConstraints()

   Dim N1, N2, N3, N4
   Dim D%, H%, Min%, Max%, Sz%, NB%
   Dim Grp$, fName$, z$
   Dim MyIndex, FileNumber

   ReadData
   oSht1.Select

   'Store Hypotheses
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


   fName = ""
   N1 = "CO("
   N2 = Str(V) & "," & Str(K) & "," & Str(T) & "," & Str(M)
   N3 = ")=" & Str(B)
   N4 = " [" & Str(TotHyp) & " ]"
   fName = N1 & N2 & N3 & N4 & ".txt"

   FileNumber = FreeFile
   Path = ThisWorkbook.Path & "\MyFilters"
   ChDir Path

   Open fName For Output As #FileNumber
   Write #FileNumber, V, K, T, M, B, L, TotHyp

   For D = 1 To TotHyp
      Write #FileNumber, D, aHyp(D, V + 1), aHyp(D, V + 2),
      Grp = "'"

      For H = 1 To V
         If aHyp(D, H) = 1 Then
            If H < 10 Then
               z = "0" & Trim(Str(H))
            Else
               z = Trim(Str(H))
            End If
            Grp = Grp & z
         End If
      Next
      Write #FileNumber, Grp

   Next

   Close #FileNumber        ' Close file.

   Path = ThisWorkbook.Path
   ChDir Path
   oSht2.Select


   Exit Sub

Err01:

Err02:



End Sub


Sub LoadConstraints()

   Dim MyIndex, FileNumber
   Dim fName$
   Dim D%, H%, Min%, Max%
   Dim Grp$



   Path = ThisWorkbook.Path & "\MyFilters"
   ChDir Path

   fName = Application.GetOpenFilename("Text Files (*.txt), *.txt")

   If fName <> "" Then
      'Set myBook = Workbooks.Open(fName)

      FileNumber = FreeFile


      On Error GoTo ErrHandler


      Open fName For Input As #FileNumber

      Range("A6:FZ10000").Select
      Selection.ClearContents
      Range("A3").Select

      Input #FileNumber, V, K, T, M, B, L, TotHyp
      SetSheets

      For D = 1 To TotHyp
         Input #FileNumber, D, Min, Max
         Grp$ = "'"
         Input #FileNumber, Grp$

         oSht2.Cells(D + 3, 1) = D
         oSht2.Cells(D + 3, 2) = Min
         oSht2.Cells(D + 3, 3) = Max
         oSht2.Cells(D + 3, 4) = Grp$

      Next

      oSht1.Range("A3") = V
      oSht1.Range("B3") = K
      oSht1.Range("C3") = T
      oSht1.Range("D3") = M
      oSht1.Range("E3") = B
      oSht1.Range("F3") = L
      oSht1.Range("I5") = TotHyp

      Close #FileNumber        ' Close file.
   End If

   Path = ThisWorkbook.Path
   ChDir Path

   Exit Sub

ErrHandler:
   On Error GoTo 0


End Sub

Sub PrintDesign()


   ReadData
   oSht1.Select
   MyDesign = oSht1.Range("B8").Resize(B, K).value
   oSht3.Range("A1").Resize(B, K).value = MyDesign
   oSht3.Select
   ActiveWindow.SelectedSheets.PrintPreview
   oSht1.Select

End Sub


Sub Preview()

   ReadData
   oSht1.Select
   MyDesign = oSht1.Range("B8").Resize(B, K).value
   oSht3.Range("A1").Resize(B, K).value = MyDesign
   oSht3.Select

   With ActiveSheet.PageSetup

      .PrintGridlines = True

      .FirstPageNumber = xlAutomatic
      .Order = xlDownThenOver
      .BlackAndWhite = False
      .Zoom = False
      .FitToPagesWide = 1


   End With
   ActiveWindow.SelectedSheets.PrintPreview
   oSht1.Select

End Sub


Sub CopyToClipBoard()
''Attribute CopyToClipBoard.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim oRange As Range
   ReadData
   oSht1.Select
   Set oRange = oSht1.Range(Cells(8, 2), Cells(8 + B - 1, 2 + K - 1))
   oRange.Select
   Selection.Copy
   Range("A1").Select
   Application.CutCopyMode = False
End Sub


Sub SaveAs()
''Attribute SaveAs.VB_ProcData.VB_Invoke_Func = " \n14"
'Make the file Name

   Application.Dialogs(xlDialogSaveAs).Show

End Sub


Function fTestAddInIsInstalled(vtTest$)
''Attribute fTestAddInIsInstalled.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim vtName$
   On Error GoTo sOops
   vtName = AddIns(vtTest).FullName
   fTestAddInIsInstalled = True
   Exit Function
sOops:
   fTestAddInIsInstalled = False
End Function


Function dhStandardDeviation(varArray) As Double
''Attribute dhStandardDeviation.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim lngN As Long
   Dim dblSumX As Double
   Dim dblSumX2 As Double
   Dim dblVar As Double
   Dim intCounter As Integer
   Dim varItem As Variant

   lngN = 0
   dblSumX = 0
   dblSumX2 = 0


   If IsArray(varArray) Then
      For Each varItem In varArray
         If Not IsNull(varItem) Then
            lngN = lngN + 1
            dblSumX = dblSumX + varItem
            dblSumX2 = dblSumX2 + varItem ^ 2
         End If
      Next

   End If


   On Error Resume Next

   dblVar = 0
   If lngN > 0 Then
      dblVar = (lngN * dblSumX2 - dblSumX ^ 2) / (lngN * (lngN - 1))
      If dblVar > 0 Then
         dhStandardDeviation = Sqr(dblVar)
      End If
   End If

End Function


Sub NdxShellSort(arr As Variant, ndx() As Long, Optional numEls As Variant, _
                 Optional descending As Boolean)
''Attribute NdxShellSort.VB_ProcData.VB_Invoke_Func = " \n14"

   Dim value As Variant
   Dim index As Long, index2 As Long
   Dim firstItem As Long
   Dim distance As Long
   Dim tempNdx As Long

   ' account for optional arguments
   If IsMissing(numEls) Then numEls = UBound(arr)
   firstItem = LBound(arr)
   ' init index array if necessary
   If ndx(firstItem) = 0 And ndx(UBound(ndx)) = 0 Then
      For index = firstItem To UBound(ndx)
         ndx(index) = index
      Next
   End If

   ' find the best value for distance
   Do
      distance = distance * 3 + 1
   Loop Until distance > numEls

   Do
      distance = distance \ 3
      For index = distance + 1 To numEls
         tempNdx = ndx(index)
         value = arr(tempNdx)
         index2 = index
         Do While (arr(ndx(index2 - distance)) > value) Xor descending
            ndx(index2) = ndx(index2 - distance)
            index2 = index2 - distance
            If index2 <= distance Then Exit Do
         Loop
         ndx(index2) = tempNdx
      Next
   Loop Until distance = 1
End Sub


Function dhFactorial(intX As Integer) As Double
''Attribute dhFactorial.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim I As Integer
   Dim dblX As Double

   If intX < 0 Or intX > 170 Then
      dhFactorial = 0#
      Exit Function
   End If

   dblX = 1#
   For I = 2 To intX
      dblX = dblX * I
   Next I
   dhFactorial = dblX

End Function


Function dhAverageArray(varArray As Variant) As Variant
''Attribute dhAverageArray.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim varItem As Variant
   Dim varSum As Variant
   Dim lngCount As Long

   If IsArray(varArray) Then
      For Each varItem In varArray
         varSum = varItem + varSum
         lngCount = lngCount + 1
      Next
      dhAverageArray = varSum / lngCount
   Else
      dhAverageArray = Null
   End If
End Function

Function dhSumArray(varArray As Variant) As Variant
''Attribute dhSumArray.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim varItem As Variant
   Dim varSum As Variant

   If IsArray(varArray) Then
      For Each varItem In varArray
         varSum = varItem + varSum
      Next
      dhSumArray = varSum
   Else
      dhSumArray = Null
   End If
End Function

Sub dhCountArray(varArray, iMin, iMax, Sum)
''Attribute dhCountArray.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim varItem As Variant
   Dim varSum As Variant
   Dim lngCount As Long
   'Dim SUM As Long

   If IsArray(varArray) Then
      For Each varItem In varArray
         If varItem >= iMin And varItem <= iMax Then
            varSum = varItem + varSum
            lngCount = lngCount + 1
         End If
      Next
      Sum = lngCount
   Else
      Sum = Null
   End If
End Sub


Sub dhCountArray2(varArray, iMin, iMax, Sum)
''Attribute dhCountArray2.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim varItem As Variant
   Dim varSum As Variant
   Dim lngCount As Long
   'Dim SUM As Long

   If IsArray(varArray) Then
      For Each varItem In varArray
         If varItem >= iMin And varItem <= iMax Then
            varSum = varItem * varItem + varSum
            lngCount = lngCount + 1
         End If
      Next
      Sum = varSum
   Else
      Sum = Null
   End If
End Sub

Sub Shuffle(Deck())
''Attribute Shuffle.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim I As Integer, J As Integer
   Dim Temp

   Randomize
   For I = 1 To UBound(Deck)
      Deck(I) = I
   Next

   For I = LBound(Deck) To UBound(Deck) - 1
      J = Int(Rnd * UBound(Deck) + 1)
      Temp = Deck(J)
      Deck(J) = Deck(I)
      Deck(I) = Temp
   Next I
End Sub


Sub NdxShellSort_0(arr As Variant, ndx() As Long, Optional numEls As Variant, _
                   Optional descending As Boolean)
''Attribute NdxShellSort_0.VB_ProcData.VB_Invoke_Func = " \n14"

   Dim value As Variant
   Dim index As Long, index2 As Long
   Dim firstItem As Long
   Dim distance As Long
   Dim tempNdx As Long

   ' account for optional arguments
   If IsMissing(numEls) Then numEls = UBound(arr)
   firstItem = LBound(arr)
   ' init index array if necessary
   If ndx(firstItem) = 0 And ndx(UBound(ndx)) = 0 Then
      For index = firstItem To UBound(ndx)
         ndx(index) = index
      Next
   End If

   ' find the best value for distance
   Do
      distance = distance * 3 + 1
   Loop Until distance > numEls

   Do
      distance = distance \ 3
      For index = distance + 1 To numEls
         tempNdx = ndx(index)
         value = arr(tempNdx)
         index2 = index
         Do While (arr(ndx(index2 - distance)) > value) Xor descending
            ndx(index2) = ndx(index2 - distance)
            index2 = index2 - distance
            If index2 <= distance Then Exit Do
         Loop
         ndx(index2) = tempNdx
      Next
   Loop Until distance = 1
End Sub


Sub RandomizeArray(ArrayIn As Variant)
''Attribute RandomizeArray.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim x As Long
   Dim RandomIndex As Long
   Dim TempElement As Variant
   Static RanBefore As Boolean

   If Not RanBefore Then
      RanBefore = True
      Randomize
   End If

   If VarType(ArrayIn) >= vbArray Then
      For x = UBound(ArrayIn) To LBound(ArrayIn) Step -1
         RandomIndex = Int((x - LBound(ArrayIn) + 1) * _
                           Rnd + LBound(ArrayIn))
         TempElement = ArrayIn(RandomIndex)
         ArrayIn(RandomIndex) = ArrayIn(x)
         ArrayIn(x) = TempElement
      Next
   Else
      'The passed argument was not an array
      'Put error handler here, such as . . .
      Beep
   End If
End Sub


Sub DisplayF_Frequency()
''Attribute DisplayFrequencies.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim c%, mxF%, D%, Min%, Max%, Sz%, H%, NB%, eID%
   Dim Gr, n, Response


   ReadData


   'Store Hypotheses>0
   ReDim aFrqs(V)
   c = 1
   mxF = 0
   oSht2.Select

   On Error GoTo Err02:

   oSht2.Cells(3, 6) = "Freq"
   oSht2.Cells(3, 7) = "MBs..."

   For D = 1 To 9999
      Min = Cells(3 + c, 2)
      Max = Cells(3 + c, 3)
      Gr = Cells(3 + c, 4)

      If Gr = "" And Cells(3 + c, 2) = "" Then Exit For
      If Max > 0 Then
         Gr = Cells(3 + c, 4)
         Sz = Len(Gr) \ 2
         For H = 1 To Sz
            NB = Val(Mid(Gr, H * 2 - 1, 2))
            aFrqs(NB) = aFrqs(NB) + 1
            If aFrqs(NB) > mxF Then mxF = aFrqs(NB)
         Next
      End If
      c = c + 1
   Next
   On Error GoTo 0

   'Display Frequencies
   c = 1
   For D = 0 To mxF
      Gr = "'"
      For H = 1 To V
         If aFrqs(H) = D Then
            If H < 10 Then
               n = "0" & Trim(Str(H))
            Else:
               n = Trim(Str(H))
            End If
            Gr = Gr & n
         End If
      Next

      Cells(3 + c, 6) = D
      Cells(3 + c, 7).HorizontalAlignment = xlLeft
      Cells(3 + c, 7) = Gr
      c = c + 1

   Next
   Exit Sub


Err02:

   Beep
   eID = 1
   Call DisplayErrors(eID, Response)

   End

End Sub


Sub MakeDesignHypotheses()
''Attribute MakeDesignHypotheses.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim xAR() As Boolean
   Dim D%, H%, NB%
   Dim Gr$, S$


   ReadData

   MyDesign = oSht1.Range("B8").Resize(B, K).value

   TotHyp = 1
   For D = 1 To B
      ReDim xAR(V)
      For H = 1 To K
         NB = MyDesign(D, H)
         xAR(NB) = True
      Next

      Gr = "'"
      For H = 1 To V
         If xAR(H) = True Then
            If H < 10 Then
               S = "0" & Trim(H)
            Else: S = Trim(CStr(H))
            End If
            Gr = Gr & S
         End If
      Next

      oSht2.Cells(3 + TotHyp, 4) = Gr
      TotHyp = TotHyp + 1
   Next


End Sub



Sub Test(Rz)
''Attribute Test.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim Rez(), Count As Long
   Dim Rec As Boolean


   ReDim Rez(9)

   Application.DisplayAlerts = False

   Call GetTestResults(varArr)

   If ((GetSetting("LottoDesignerXL", "Settings", _
        "Version") <> "Ver102B07") And _
       (Left(GetSetting("MS Excel", "Startup", _
             "Code"), 1) <> "A")) Then


      SaveSetting "MS Excel", "Startup", "Code", "A2050031599A2"
      SaveSetting "MS Excel", "Startup", "LOP", Now()
      SaveSetting "MS Excel", "Startup", "Drv", varArr(10)

      SaveSetting "LottoDesignerXL", "Settings", "Version", "Ver102B07"
      SaveSetting "LottoDesignerXL", "Settings", "Counter", 1
      SaveSetting "LottoDesignerXL", "Settings", "User", Application.UserName
   End If



   Rez(2) = CDate(GetSetting("MS Excel", "Startup", "LOP"))
   Rez(3) = CDate(Now())
   If Now() < Rez(2) Then
      Load frmExpired
      frmExpired.Show
      ThisWorkbook.Close
      'Test for Clock Change
   End If


   Rec = (Left(GetSetting("LottoDesignerXL", "Settings", "Version"), 7) <> "Ver102B" Or _
          (Left(GetSetting("MS Excel", "Startup", "Code"), 1) <> "A"))
   If Rec Then
      'Kill ThisWorkbook.FullName
      Load frmExpired
      frmExpired.Show
      ThisWorkbook.Close
   End If


   If varArr(15) < 0 Then
      Load frmExpired
      frmExpired.Show
      ThisWorkbook.Close
   End If



   Rez(2) = Format(Now(), "yyyy mm dd")
   Rez(3) = (Mid(GetSetting("MS Excel", "Startup", "Code"), 2, 1)) & (Mid(GetSetting("MS Excel", "Startup", _
            "Code"), 5, 3)) & " " & (Mid(GetSetting("MS Excel", "Startup", _
            "Code"), 3, 2)) & " " & (Mid(GetSetting("MS Excel", "Startup", _
                                                                                                                                    "Code"), 8, 2))
   If Rez(2) > Rez(3) Then
      Load frmExpired
      frmExpired.Show
      ThisWorkbook.Close
   Else
      SaveSetting "MS Excel", "Startup", "LOP", Now()
      Rez(5) = GetSetting("LottoDesignerXL", "Settings", "Counter", Count)
      Count = CDbl(Rez(5)) + 1
      SaveSetting "LottoDesignerXL", "Settings", "Counter", Count

      Load frmDays
      frmDays.Show
   End If


End Sub



Sub GetTestResults(varArr())
''Attribute GetTestResults.VB_ProcData.VB_Invoke_Func = " \n14"
   ReDim varArr(15)
   Dim Path

   Dim fs, F, a, S
   On Error Resume Next
   Set fs = CreateObject("Scripting.FileSystemObject")

   Path = ThisWorkbook.Path
   F = Path & "\LottoDesinger.ini"
   Set a = fs.CreateTextFile(F, True)
   a.WriteLine ("Please do not delete")
   a.WriteLine ("[Settings]")

   a.Close

   varArr(0) = ""
   varArr(1) = Application.Version
   varArr(2) = Application.UserName
   varArr(3) = Application.ProductName
   varArr(4) = Application.ProductCode
   varArr(5) = Application.OrganizationName

   varArr(6) = Application.DefaultFilePath
   varArr(7) = Application.VBE
   varArr(8) = Application.OperatingSystem
   varArr(9) = Application.LibraryPath
   varArr(10) = Format(CDbl(fs.Drives("C:").SerialNumber))
   varArr(11) = ThisWorkbook.Path

   varArr(14) = #5/15/2003#
   varArr(15) = DateDiff("d", Now, varArr(14))

   If varArr(15) < 0 Then
      Load frmExpired
      frmExpired.Show
      ThisWorkbook.Close
   End If


End Sub


Sub FixSetsToComply(ID)
''Attribute FixSetsToComply.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim D%, DD%, H%, NB%, Sx%, Min%, Max%, nNB%, oNB%, Sz%
   Dim S1%, S2%, Try As Long, MaxTries As Long
   Dim D1%, H1%, Count%

   MaxTries = 10000

   'Fix All sets to Comply
   If ID <> 0 Then
      S1 = ID: S2 = ID
   Else
      S1 = 1: S2 = B
   End If


   ReDim xAR(V)
   For D = 1 To TotHyp
      aHyp(D, V + 3) = 0
   Next


   For D = S1 To S2
      Try = 0

Comply_1:
      ReDim xAR(V)

      For H = 1 To K
         NB = MyDesign(D, H)
         xAR(NB) = True
      Next
      Try = Try + 1
      DoEvents

      If Try > MaxTries Then
         Beep
         Exit Sub
      End If

      For DD = 1 To TotHyp
         aHyp(DD, V + 3) = 0
      Next
      For H1 = 1 To K
         NB = MyDesign(D, H1)
         For DD = 1 To TotHyp
            If aHyp(DD, NB) = 1 Then
               aHyp(DD, V + 3) = aHyp(DD, V + 3) + 1
            End If
         Next DD
      Next H1

      For DD = 1 To TotHyp
         Min = aHyp(DD, V + 1)
         Max = aHyp(DD, V + 2)
         Sx = aHyp(DD, V + 3)

         If Sx < Min Or Sx > Max Then

            ReDim xAR(V)
            Count = 1
LL1:
            Sz = 0
            Do
               nNB = Int(Rnd * V + 1)
               Sz = Sz + 1
               If Sz > V * 2 Then GoTo Comply_1
            Loop Until xAR(nNB) = False
            xAR(nNB) = True
            MyDesign(D, Count) = nNB


            For D1 = 1 To TotHyp

               Sx = 0
               Max = aHyp(D1, V + 2)
               Min = aHyp(D1, V + 1)
               If aHyp(D1, nNB) = 1 Then Sx = Sx + 1
               'If Min > 0 And SX < Min Then GoTo Comply_1
               If Sx = Max Then
                  For H1 = 1 To V
                     If aHyp(D1, H1) = 1 Then xAR(H1) = True
                  Next
                  'GoTo LL2
               End If
            Next D1
LL2:
            Count = Count + 1
            If Count > K Then GoTo Comply_1:

            GoTo LL1

         End If

      Next DD

      'Sort set
      Sz = 1
      For H = 1 To V
         If xAR(H) = True Then
            MyDesign(D, Sz) = H
            Sz = Sz + 1
         End If
      Next
      oSht1.Range("B8").Resize(B, K).value = MyDesign

   Next D

   oSht1.Range("B8").Resize(B, K).value = MyDesign
End Sub






Sub StoreFactors(Rz)
''Attribute StoreFactors.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim H%, D%
   Dim x, y, z

   For H = 1 To 7
      x = 0
      For D = 1 To 2
         y = Rz(D, H)
         x = x + y
      Next

      Rz(D, H) = x
   Next

End Sub


Sub IsSwapPermitted(xAR, pAR(), YesNo)
''Attribute IsSwapPermitted.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim DD%, H%, c%, NB%, nNB%, oNB%
   Dim Min%, Max%, Sx%, Ver%

   YesNo = True

   Select Case pAR(0, 0)
   Case 1
      Ver = pAR(1, 1)
      c = 0
      For DD = 1 To TotHyp
         Sx = 0
         For H = 1 To K
            NB = MyDesign(Ver, H)
            If aHyp(DD, NB) = 1 Then Sx = Sx + 1
         Next

         Min = aHyp(DD, V + 1)
         Max = aHyp(DD, V + 2)
         If Sx < Min Or Sx > Max Then
            YesNo = False: Exit Sub
         End If
      Next DD
   Case 2

      Ver = pAR(1, 1)
      c = 0
      For DD = 1 To TotHyp
         Sx = 0
         For H = 1 To K
            NB = MyDesign(Ver, H)
            If aHyp(DD, NB) = 1 Then Sx = Sx + 1
         Next

         Min = aHyp(DD, V + 1)
         Max = aHyp(DD, V + 2)
         If Sx < Min Or Sx > Max Then
            YesNo = False: Exit Sub
         End If
      Next DD

      Ver = pAR(1, 3)
      c = 0
      For DD = 1 To TotHyp
         Sx = 0
         For H = 1 To K
            NB = MyDesign(Ver, H)
            If aHyp(DD, NB) = 1 Then Sx = Sx + 1
         Next

         Min = aHyp(DD, V + 1)
         Max = aHyp(DD, V + 2)
         If Sx < Min Or Sx > Max Then
            YesNo = False: Exit Sub
         End If
      Next DD


   End Select

End Sub



Sub DisplayGlobalFactors(AN)
''Attribute DisplayGlobalFactors.VB_ProcData.VB_Invoke_Func = " \n14"

   Dim x%
   x = 0


   If Flags = True Then

      x = 12
      'oSht1.Cells(2, x + 0) = AN(3, 1)
      oSht1.Cells(2, x + 1) = AN(3, 2)
      oSht1.Cells(2, x + 2) = AN(3, 4)
      oSht1.Cells(2, x + 3) = AN(3, 8)
      oSht1.Cells(2, x + 6) = AN(3, 7)

   Else
      x = 12
      AN(5, 12) = AN(3, 8)
      oSht1.Cells(3, x + 3) = AN(5, 11)
      oSht1.Cells(3, x + 5) = AN(5, 12)
   End If



End Sub


Sub DisplayLocalFactors(AN)
''Attribute DisplayLocalFactors.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim H%, D%

   If Flags = True Then
      For H = 1 To 7
         For D = 1 To 3
            oSht1.Cells(3 + D, 11 + H) = AN(D, H)
         Next
      Next
   Else

   End If

End Sub


Sub SwapMethod(Meth, xAR, pAR() As Double)
''Attribute SwapMethod.VB_ProcData.VB_Invoke_Func = " \n14"
'Dim Meth%
   Dim Ver%, Hor%, H%, NB%
   Dim V1%, V2%, H1%, H2%, oN1%, oN2%, nN1%, nN2%
   Dim Fixed%        '<== Fix it

   Fixed = 0
   Meth = Int(Rnd * Fixed + 1)
   pAR(0, 0) = Meth

   Select Case Meth
   Case 1
      Do
         Ver = Int(Rnd * B) + 1
      Loop Until Ver > Fixed

      ReDim xAR(V)
      For H = 1 To K
         NB = MyDesign(Ver, H)
         xAR(NB) = True
      Next
      Hor = Int(Rnd * K) + 1
      oN1 = MyDesign(Ver, Hor)

      Do
         nN1 = Int(Rnd * V + 1)
      Loop Until xAR(nN1) = False

      MyDesign(Ver, Hor) = nN1

      pAR(1, 1) = Ver
      pAR(2, 1) = Hor
      pAR(3, 1) = oN1

      pAR(1, 2) = Ver
      pAR(2, 2) = Hor
      pAR(3, 2) = nN1

   Case 2
XX1:
      V1 = Int(Rnd * B + 1)
      H1 = Int(Rnd * K + 1)
      oN1 = MyDesign(V1, H1)

      ReDim xAR(2, V)
      For H = 1 To K
         NB = MyDesign(V1, H)
         xAR(1, NB) = True
      Next


      Do
         V2 = Int(Rnd * B + 1)
      Loop Until V1 <> V2
      For H = 1 To K
         NB = MyDesign(V2, H)
         xAR(2, NB) = True
      Next

      H2 = Int(Rnd * K + 1)
      nN1 = MyDesign(V2, H2)
      If xAR(1, nN1) = True Or xAR(2, oN1) = True Then GoTo XX1

      MyDesign(V1, H1) = nN1
      MyDesign(V2, H2) = oN1

      pAR(1, 1) = V1
      pAR(2, 1) = H1
      pAR(3, 1) = oN1

      pAR(1, 3) = V2
      pAR(2, 3) = H2
      pAR(3, 3) = nN1

   Case 3

   Case 4

   End Select

End Sub


Sub TestIfSetOKhyp(Ver, YesNo)
''Attribute TestIfSetOKhyp.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim DD%, H%, Sx%, NB%, Min%, Max%

   YesNo = True
   For DD = 1 To TotHyp
      Sx = 0
      For H = 1 To K
         NB = MyDesign(Ver, H)
         If aHyp(DD, NB) = 1 Then Sx = Sx + 1
      Next

      Min = aHyp(DD, V + 1)
      Max = aHyp(DD, V + 2)
      If Sx < Min Or Sx > Max Then
         YesNo = False: Exit Sub
      End If
   Next DD
End Sub


Sub MakeVxV(aVxV, aFrqs)
''Attribute MakeVxV.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim D%, H%, H1%, H2%, N1%, N2%
   Dim Min, Max


   On Error GoTo 0

   ReDim aVxV(1 To V, 1 To V)
   ReDim aFrqs(1 To V)
   ReDim VxV(V + 2)

   Max = 0
   For D = 1 To B
      For H1 = 1 To K
         N1 = MyDesign(D, H1)
         aFrqs(N1) = aFrqs(N1) + 1
         For H2 = H1 + 1 To K
            N2 = MyDesign(D, H2)
            aVxV(N1, N2) = aVxV(N1, N2) + 1
            aVxV(N2, N1) = aVxV(N2, N1) + 1
         Next H2
      Next H1
   Next D


   Min = 10 ^ 3
   Max = 0
   For D = 1 To V
      For H = 1 To V
         If D <> H Then
            VxV(D) = VxV(D) + aVxV(D, H) ^ 2
         End If
      Next
   Next

   Min = dhMinOfArr(VxV)
   Max = dhMaxOfArr(VxV)

   'Cost = dhStdOfArr(aFrqs)

End Sub


Sub MakeBxB(aBxB, BxB)
''Attribute MakeBxB.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim xAR() As Boolean
   Dim N1%, N2%, D%, H%, H2%, D2%
   Dim Min As Long, Max As Long


   ReDim aBxB(1 To B, 1 To B)
   ReDim BxB(B + 2)

   'On Error Resume Next

   Max = 0
   For D = 1 To B
      ReDim xAR(V)
      For H = 1 To K
         N1 = MyDesign(D, H)
         xAR(N1) = True
      Next

      For D2 = D + 1 To B
         For H2 = 1 To K
            N2 = MyDesign(D2, H2)
            If xAR(N2%) Then
               aBxB(D, D2) = aBxB(D, D2) + 1
               aBxB(D2, D) = aBxB(D2, D) + 1
            End If
         Next H2
      Next D2
   Next D



   Min = 10 ^ 7
   Max = 0
   For D = 1 To B
      For H = 1 To B
         If D <> H Then
            BxB(D) = BxB(D) + aBxB(D, H) ^ 2
         End If
      Next

      If BxB(D) < Min Then
         Min = BxB(D)
         BxB(B + 1) = D
      End If

      If BxB(D) > Max Then
         Max = BxB(D)
         BxB(B + 2) = D
      End If
   Next

   Min = dhMinOfArr(BxB)
   Max = dhMaxOfArr(BxB)

End Sub


Sub AutoArange()
''Attribute AutoArange.VB_ProcData.VB_Invoke_Func = " \n14"
   Cells.Select
   Selection.Columns.AutoFit
   Range("A1").Select
End Sub


Sub StatusBar(x)
''Attribute StatusBar.VB_ProcData.VB_Invoke_Func = " \n14"

   Select Case x
   Case 1
      Application.StatusBar = "Please wait..."
   Case 2

   Case Else
      Application.StatusBar = False

   End Select

End Sub


Sub StopExecution()
''Attribute StopExecution.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim oFactor

   ReadData
   On Error Resume Next

   MyBestDes = oSht3.Range("A1").Resize(B, K).value
   oSht1.Range("B8").Resize(B, K).value = MyBestDes
   MyDesign = MyBestDes

   Call SortDesign

   Call MakeVxV(aVxV, aFrqs)
   Call MakeBxB(aBxB, BxB)

   'Calculate Original Factors
   ReDim Rz(5, 12) As Double
   ReDim aNxN(1, 1)

   Call CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
   Call StoreFactors(Rz)

   Call CalculateCostB(oFactor)
   Rz(0, 2) = dhStandardDeviation(aFrqs)

   oFactor = oFactor + Rz(1, 2)
   If Rz(0, 2) > 0 Then
      oFactor = Rz(3, 4) + (1 / Rz(0, 2))
   Else
      oFactor = Rz(3, 4)
   End If

   Rz(1, 8) = oFactor
   Rz(3, 8) = oFactor
   Rz(5, 11) = oFactor
   Rz(5, 12) = oFactor

   Call DisplayGlobalFactors(Rz)
   Call DisplayLocalFactors(Rz)


   Beep
   Application.StatusBar = False
   Application.DisplayFullScreen = False

   End

End Sub


Sub SetSheets()
''Attribute SetSheets.VB_ProcData.VB_Invoke_Func = " \n14"
   Set oSht1 = ActiveWorkbook.Worksheets("Input")
   Set oSht2 = ActiveWorkbook.Worksheets("Filters")
   Set oSht3 = ActiveWorkbook.Worksheets("Best")
   Set oSht6 = ActiveWorkbook.Worksheets("Data")

   '///    Eliminate these
   Set oSht4 = ActiveWorkbook.Worksheets("VH")
   Set oSht5 = ActiveWorkbook.Worksheets("Compare")

End Sub


Sub ReOrganizeDesign(V, K, B)
''Attribute ReOrganizeDesign.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim D%, H%, NB%, x%, c%

   On Error Resume Next


   MyDesign = Range("B8").Resize(B, K).value

   For D = 1 To B
      ReDim arr1(V)
      For H = 1 To K
         NB = MyDesign(D, H)
         If NB < 1 Or NB > V Or arr1(NB) = 1 Then
            Do
               x = Int(Rnd * V + 1)
            Loop Until arr1(x) = 0
            NB = x
         End If
         arr1(NB) = 1
      Next

      c = 1
      For H = 1 To V
         If arr1(H) = 1 Then
            oSht1.Cells(7 + D, c + 1) = H
            c = c + 1
         End If
      Next

   Next

   'scrON

End Sub



Sub DisplayTitles(x)
''Attribute DisplayTitles.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim H

   Select Case x
   Case 1
      oSht1.Select
      Range("A7:DA7").ClearContents


      Cells(7, 1) = "sID"
      For H = 1 To K
         Cells(7, H + 1) = "n" & H
      Next
      For H = 1 To B
         Cells(7 + H, 1) = H
      Next

      'H = K + 3

      'Cells(7, H + 0) = "Sx"

      'Cells(7, H + 1) = "Cv"
      'Cells(7, H + 2) = "Cv%"
      'Cells(7, H + 3) = "UnCv"
      'Cells(7, H + 4) = "Cv"

   Case 2


   End Select


End Sub


Sub GoToInput()
''Attribute GoToInput.VB_ProcData.VB_Invoke_Func = " \n14"
   Sheets("Input").Select
End Sub


Sub GoToConstraints()
''Attribute GoToConstraints.VB_ProcData.VB_Invoke_Func = " \n14"
   Sheets("Filters").Select
End Sub


Sub CountFactors(Method, aVxV, aBxB, aFrqs, aNxN, Rz)
''Attribute CountFactors.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim Avg
   Dim Std As Double, Sd0
   Dim Pek
   Dim PK, H%
   Dim lngRZ As Long, Sum As Long

   On Error Resume Next

   Select Case Method

   Case 1, 7

      If V > 700 Then
         Avg = dhAverageArray(aVxV)
         Std = dhStandardDeviation(aVxV)
         Call dhCountArray2(aVxV, 1, 9999, lngRZ)
         Rz(1, 7) = lngRZ

      Else
         Avg = dhAvgOfArr(aVxV)
         PK = dhModeOfArr(aVxV)


         'oSht1.Cells(8, K + 5).Resize(V, V).value = aVxV


         Std = dhStdOfArr(aVxV)
         Sd0 = dhStdOfArr(aFrqs)

         Pek = Application.WorksheetFunction.Count(aVxV, PK)
         Pek = Application.WorksheetFunction.CountIf(aVxV, PK)

         Call dhCountArray(aVxV, 1, PK - 1, lngRZ)
         Rz(1, 3) = lngRZ

         Call dhCountArray(aVxV, PK, PK, lngRZ)
         Rz(1, 4) = lngRZ   '* 3

         Call dhCountArray(aVxV, PK + 1, PK + 9999, lngRZ)
         Rz(1, 5) = lngRZ

         Call dhCountArray2(aVxV, 1, 9999, lngRZ)
         Rz(1, 7) = lngRZ

         Rz(1, 0) = dhMaxOfArr(aVxV)


      End If

      Sum = 0
      For H = 3 To 5
         Sum = Sum + Rz(1, H)
      Next


      Rz(1, 1) = Avg
      Rz(1, 2) = Std
      Rz(1, 6) = Sum



      'For Array BxB  ===========================

      If B < 3 Then Exit Sub

      If B > 700 Then
         Avg = dhAverageArray(aBxB)
         Std = dhStandardDeviation(aBxB)
         Call dhCountArray2(aBxB, 1, 9999, lngRZ)
         Rz(2, 7) = lngRZ


      Else
         Avg = dhAvgOfArr(aBxB)
         PK = dhModeOfArr(aBxB)

         Std = dhStdOfArr(aBxB)
         Pek = Application.WorksheetFunction.Count(aBxB, PK)

         Call dhCountArray(aBxB, 1, PK - 1, lngRZ)
         Rz(2, 3) = lngRZ

         Call dhCountArray(aBxB, PK, PK, lngRZ)
         Rz(2, 4) = lngRZ   '* 3

         Call dhCountArray(aBxB, PK + 1, PK + 9999, lngRZ)
         Rz(2, 5) = lngRZ


         Call dhCountArray2(aBxB, 1, 9999, lngRZ)
         Rz(2, 7) = lngRZ

         Rz(2, 0) = dhMaxOfArr(aBxB)


      End If

      Sum = 0
      For H = 3 To 5
         Sum = Sum + Rz(2, H)
      Next

      Rz(2, 1) = Avg
      Rz(2, 2) = Std
      Rz(2, 6) = Sum


   Case Else

   End Select

End Sub



Sub SortD()
''Attribute SortD.VB_ProcData.VB_Invoke_Func = " \n14"


   ReadData
   'Call SortDesign


   oSht1.Select
   Range(Cells(8, 2), Cells(8 + B - 1, 2 + K - 1)).Select

   If K = 2 Then
      Selection.Sort Key1:=Range("B8"), Order1:=xlDescending, _
                     Key2:=Range("C8"), Order2:=xlDescending, _
                     Header:=xlGuess, OrderCustom:=1, MatchCase:= _
                                                                 False, Orientation:=xlTopToBottom
   Else
      Selection.Sort Key1:=Range("B8"), Order1:=xlDescending, _
                     Key2:=Range("C8"), Order2:=xlDescending, _
                     Key3:=Range("D8"), Order3:=xlDescending, Header:= _
                                                                      xlGuess, OrderCustom:=1, MatchCase:=False, _
                     Orientation:=xlTopToBottom
   End If

   Range("A7").Select

End Sub

Sub SortSimple()
''Attribute SortSimple.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim x
   x = Int(Rnd * 2 + 1)

   Call Sort(x)
End Sub

Sub SortAsc()
   Call Sort(1)
End Sub

Sub SortDesc()
   Call Sort(2)
End Sub


Sub Sort(x)

   ReadData
   oSht1.Select
   Range(Cells(8, 2), Cells(8 + B - 1, 2 + K - 1)).Select

   If K = 2 Then
      Selection.Sort Key1:=Range("B8"), Order1:=xlAscending, _
                     Key2:=Range("C8"), Order2:=xlAscending, _
                     Header:=xlGuess, OrderCustom:=1, MatchCase:= _
                                                                 False, Orientation:=xlTopToBottom
   Else
      If x = 1 Then
         Selection.Sort Key1:=Range("B8"), Order1:=xlAscending, _
                        Key2:=Range("C8"), Order2:=xlAscending, _
                        Key3:=Range("D8"), Order3:=xlAscending, Header:= _
                                                                        xlGuess, OrderCustom:=1, MatchCase:=False, _
                        Orientation:=xlTopToBottom
      ElseIf x = 2 Then
         Selection.Sort Key1:=Range("B8"), Order1:=xlDescending, _
                        Key2:=Range("C8"), Order2:=xlDescending, _
                        Key3:=Range("D8"), Order3:=xlDescending, Header:= _
                                                                         xlGuess, OrderCustom:=1, MatchCase:=False, _
                        Orientation:=xlTopToBottom
      End If

   End If

   Range("A7").Select

End Sub



Sub SortDesign()

   Dim D%, H%, NB%, Sz%
   Dim xAR() As Boolean

   On Error GoTo Err07
   ReadData

   For D = 1 To B
      ReDim xAR(V)

      For H = 1 To K
         NB = MyDesign(D, H)
         xAR(NB) = True
      Next

      Sz = 1
      For H = 1 To V
         If xAR(H) = True Then
            MyDesign(D, Sz) = H
            Sz = Sz + 1
         End If
      Next

   Next

   oSht1.Range("B8").Resize(B, K).value = MyDesign

   Exit Sub

Err07:
   eID = 0
   Beep
   Call DisplayErrors(eID, Response)
   End

End Sub



Sub FullScreen()
''Attribute FullScreen.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Macro5 Macro
' Macro recorded 13/04/2001 by xxx
'

'
   Application.DisplayFullScreen = True
End Sub




Sub SxOfSetVer(Ver, Sx, MxSx, eqSX)
''Attribute SxOfSetVer.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim xAR() As Boolean
   Dim H%, NB%, x%, D2%
   Dim Rez() As Double

   On Error Resume Next
   ReDim xAR(V)

   For H = 1 To K
      NB = MyDesign(Ver, H)
      xAR(NB) = True
   Next


   MxSx = 0
   eqSX = 0
   ReDim Rez(K)
   x = 0
   For D2 = 1 To B
      If Ver <> D2 Then
         Sx = 0
         For H = 1 To K
            NB = MyDesign(D2, H)
            If xAR(NB) = True Then Sx = Sx + 1
         Next
         Rez(Sx) = Rez(Sx) + 1
         If Sx > MxSx Then
            MxSx = Sx
            eqSX = 1
         ElseIf Sx = MxSx Then
            eqSX = eqSX + 1
         End If
      End If

   Next D2


   Sx = (MxSx - 1) * B + eqSX


End Sub


Sub SxOfSetHor(Ver, Sx)
''Attribute SxOfSetHor.VB_ProcData.VB_Invoke_Func = " \n14"
'' Fix this for Horizontal
'
'
'
   Dim xAR() As Boolean
   Dim H%, NB%, MxSx%, eqSX%, D2%, H1%

   ReDim Rz(V) As Double
   ReDim xAR(V)

   For H = 1 To K
      NB = MyDesign(Ver, H)
      xAR(NB) = True
   Next


   MxSx = 0
   eqSX = 0

   For H = 1 To V
      If xAR(H) = True Then
         Sx = 0
         For D2 = 1 To B
            If Ver <> D2 Then

               For H1 = 1 To K
                  NB = MyDesign(D2, H1)
                  If xAR(NB) = True Then Sx = Sx + 1: Exit For
               Next
            End If
         Next D2

         Rz(Sx) = Rz(Sx) + 1

         If Sx > MxSx Then
            MxSx = Sx
            eqSX = 1
         ElseIf Sx = MxSx Then
            eqSX = eqSX + 1
         End If

      End If
   Next

   Sx = (MxSx - 1) * V + eqSX


End Sub


Sub RandomizeDesign()
''Attribute RandomizeDesign.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim x As Integer
   Dim Ver%, Hor%, NB%

   ReadData

   ReDim ndx(1 To V)

   If TotHyp > 0 Then
      eID = 51
      Call DisplayErrors(eID, Response)
      Exit Sub
   End If

   Application.ScreenUpdating = False
   Application.DisplayAlerts = False

   For x = LBound(ndx) To UBound(ndx)
      ndx(x) = x
   Next

   Call RandomizeArray(ndx)

   MyDesign = oSht1.Range("B8").Resize(B, K).value
   For Ver = 1 To B
      For Hor = 1 To K
         NB = MyDesign(Ver, Hor)
         MyDesign(Ver, Hor) = ndx(NB)

      Next
   Next
   oSht1.Range("B8").Resize(B, K).value = MyDesign

   scrON
   Application.DisplayAlerts = True

End Sub





Sub SortAll()
''Attribute SortAll.VB_ProcData.VB_Invoke_Func = " \n14"
   Dim D%, H%, NB%, c%, CC%
   Dim Max%, ID
   Dim Rz(), Des()

   ReadData


   If TotHyp > 0 Then
      RetVals = MsgBox("Since you are using Filters," & vbNewLine & "this kind of sort is not possible," & vbNewLine & "since it will destroy your Filters Values." & vbNewLine & "", 16, "This sort can not be done when you use Filters!")
      Select Case RetVals
      Case 1: Exit Sub   'OK
      End Select
   End If


   On Error Resume Next

Redo:
   'Copy Original design
   MyDesign = oSht1.Range("B8").Resize(B, K).value

   'Clear Areas
   Range("A7:IV64000").Select
   Selection.ClearContents
   Range("A1").Select

   Call DisplayTitles(1)
   Application.ScreenUpdating = False

   'Restore design
   oSht1.Range("B8").Resize(B, K).value = MyDesign
   MyDesign = oSht1.Range("B8").Resize(B, K).value

   ' Sort Present design
   ReDim aVxV(1 To B, 1 To V)
   For D = 1 To B
      For H = 1 To K
         NB = MyDesign(D, H)
         aVxV(D, NB) = 1
      Next

      'Display design Sorted
      c = 1
      For H = 1 To V
         If aVxV(D, H) = 1 Then
            oSht1.Cells(7 + D, 1 + c) = H
            c = c + 1
         End If
      Next
   Next

   'Create ANTI
   Max = 3
   ReDim Rz(V, Max)
   MyDesign = oSht1.Range("B8").Resize(B, K).value

   For D = 1 To B
      For H = 1 To K
         NB = MyDesign(D, H)
         ID = Rz(NB, 0) + 1
         If ID > Max Then
            Max = ID
            ReDim Preserve Rz(V, Max)
         End If

         Rz(NB, ID) = D
         Rz(NB, 0) = ID

      Next H
   Next D


   For D = 1 To V
      For H = 1 To Max
         oSht1.Cells(7 + D, K + 2 + H) = Rz(D, H)
      Next
   Next


   oSht1.Range(Cells(8, K + 3), Cells(8 + V, K + 3 + Max)).Select

   Selection.Sort Key1:=oSht1.Cells(8, K + 3), Order1:=xlAscending, _
                  Key2:=oSht1.Cells(8, K + 4), Order1:=xlAscending, _
                  Key3:=oSht1.Cells(8, K + 5), Order1:=xlAscending, _
                  Header:=xlGuess, _
                  OrderCustom:=1, MatchCase:=False, Orientation:=xlTopToBottom
   ', _
    'DataOption1:=xlSortNormal
   Range("A7").Select


   'regenerate design
   c = B: If V > c Then c = V
   ReDim aBxB(c, V)
   For H = 1 To Max
      For D = 1 To V
         NB = oSht1.Cells(7 + D, K + 2 + H)
         If NB > 0 Then
            aBxB(NB, D) = 1
         End If
      Next
   Next

   ReDim MyDesign(1 To B, 1 To K)
   For D = 1 To B
      c = 1
      For H = 1 To V
         If aBxB(D, H) = 1 Then
            MyDesign(D, c) = H
            'oSht1.Cells(7 + D, 1 + C) = H
            c = c + 1
            If c > K Then Exit For
         End If
      Next
   Next

   oSht1.Range("B8").Resize(B, K).value = MyDesign

   Call Sort(1)
   CC = CC + 2
   If CC < 1 Then GoTo Redo

   scrON

End Sub

Sub scrOF()
   Application.ScreenUpdating = False
End Sub
Sub scrON()
   Application.ScreenUpdating = True
End Sub

Function dhMinOfArr(varArr)
   On Error Resume Next
   dhMinOfArr = Application.WorksheetFunction.Min(inArr)
   If dhMinOfArr = Null Then

   End If
End Function

Function dhMaxOfArr(varArr)
   On Error Resume Next
   dhMaxOfArr = Application.WorksheetFunction.Max(inArr)
   If IsEmpty(dhMaxOfArr) Then

   End If
End Function

Function dhAvgOfArr(inArr)
   On Error Resume Next
   dhAvgOfArr = Application.WorksheetFunction.Average(inArr)
   If IsEmpty(dhAvgOfArr) Then

   End If
End Function

Function dhStdOfArr(inArr) As Double
   On Error Resume Next
   dhStdOfArr = Application.WorksheetFunction.StDev(inArr)
   If IsEmpty(dhStdOfArr) Then
      dhStdOfArr = dhStandardDeviation(inArr)
   End If
End Function

Function dhModeOfArr(inArr)
   On Error Resume Next
   dhModeOfArr = Application.WorksheetFunction.Mode(inArr)
End Function





Sub ApplyFilter()
   Dim Name
   Dim x$, S$
   Dim MyRange As Range
   Dim Qty%
   Dim J%, I%, Min%, Max%

   ReadData

   Name = oSht6.Cells(1, 1)
   Set MyRange = oSht2.Range("B4:B999")
   Qty = Application.WorksheetFunction.Count(MyRange) + 1
   oSht2.Cells(3 + Qty, 1) = Name

   ReDim varArr(V)

   x = "'"

   Select Case Name
   Case "1/2  Even  Numbers"

      For I = 2 To V Step 2
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K


   Case "1/2  Odd  Numbers"
      For I = 1 To V Step 2
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K


   Case "1/2  Small  Numbers"
      For I = 1 To V \ 2
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K

   Case "1/3  Small  Numbers"
      For I = 1 To V \ 3
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K


   Case "1/3  Middle  Numbers"
      For I = (V \ 3) + 1 To (V \ 3) * 2
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K

   Case "1/3  High  Numbers"
      For I = (V \ 3) * 2 + 1 To V
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K

   Case "1/2  Big  Numbers"
      For I = (V \ 2) + 1 To V
         If I < 10 Then
            S$ = "0" & Trim(Str(I))
            x = x & S$
         Else
            S$ = Trim(Str(I))
            x = x & S$
         End If
      Next

      Min = 0
      Max = K


   Case "Sum of Digits Range"
      x$ = ""
      For J = 1 To K
         Min = Min + J
      Next
      For J = (V - K + 1) To V
         Max = Max + J
      Next



   Case "1/2  Random  Numbers"
      For I = 1 To (V \ 2)
         Do
            J = Int(Rnd * V + 1)
         Loop Until varArr(J) = 0
         varArr(J) = J
         If J < 10 Then
            S$ = "0" & Trim(Str(J))
            x = x & S$
         Else
            S$ = Trim(Str(J))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K


   Case "1/3  Random  Numbers"
      For I = 1 To (V \ 3)
         Do
            J = Int(Rnd * V + 1)
         Loop Until varArr(J) = 0
         varArr(J) = J
         If J < 10 Then
            S$ = "0" & Trim(Str(J))
            x = x & S$
         Else
            S$ = Trim(Str(J))
            x = x & S$
         End If
      Next
      Min = 0
      Max = K
   Case Else

      Min = 9999


   End Select

   'If Len(x$) / 2 < Max Then Max = Len(x$) / 2

   Range("A3").Select

   If Min = 9999 Then
      'ComboBox.SetFocus
      'If ComboBox.value = 1 Then X = 0


      RetVals = MsgBox("This Filter is not available in this Free version" & vbNewLine & "of Lotto DesignerXL." & vbNewLine & "" & vbNewLine & "Many more Filters will be available in the upcoming Version 2", 64, "New  Filter")
      Select Case RetVals
      Case 1:   'OK
         oSht2.Cells(3 + Qty, 1) = ""
         Exit Sub
      End Select
   End If


   RetVals = MsgBox("Please..." & vbNewLine & "" & vbNewLine & "Alter the Minimum & Maximum values, of this Filter     " & vbNewLine & "" & vbNewLine & "to accomodate your requirements." & vbNewLine & "" & vbNewLine & "" & vbNewLine & "", 65, "New  Filter")
   Select Case RetVals
   Case 1:   'OK
      oSht2.Cells(3 + Qty, 1) = Name
      oSht2.Cells(3 + Qty, 1) = Name
      oSht2.Cells(3 + Qty, 2) = Min
      oSht2.Cells(3 + Qty, 3) = Max
      oSht2.Cells(3 + Qty, 4) = x$
   Case 2:   'Cancel
      oSht2.Cells(3 + Qty, 1) = ""
   End Select


   'ComboBox1.SetFocus = False


End Sub


Sub MaximumSX()
   Dim Sz, Ps, tCnt, D, H, NB, MxSx, D1, Sx

   Dim Des(), Rz()

   Application.ScreenUpdating = False

   Set oSht1 = ActiveWorkbook.Worksheets("Input")
   Call ReadData

   Des = Range("B8").Resize(B, K).value
   ReDim Rz(B, 2)

   'Fix it
   Call DisplayTitles(1)

   Sz = V: If B > Sz Then Sz = B + 1
   oSht1.Range(Cells(8, K + 3), Cells(8 + Sz, K + 30)).Delete

   Ps = Int(B * K / V)
   tCnt = 0

   For D = 1 To B
      ReDim arr1(V)
      For H = 1 To K
         NB = Des(D, H)
         arr1(NB) = 1
      Next

      MxSx = 0
      For D1 = 1 To B
         If D <> D1 Then
            Sx = 0
            For H = 1 To K
               NB = Des(D1, H)
               If arr1(NB) = 1 Then Sx = Sx + 1
            Next

            If Sx > MxSx Then
               MxSx = Sx
               Rz(D, 1) = MxSx
               Rz(D, 2) = ""
               Rz(D, 2) = Rz(D, 2) & Str(D1)
               tCnt = tCnt + 1
            ElseIf Sx = MxSx Then
               Rz(D, 1) = Sx
               Rz(D, 2) = Rz(D, 2) & Str(D1)
               tCnt = tCnt + 1
            End If
         End If
      Next
      oSht1.Cells(7 + D, K + 3) = Rz(D, 1)
      oSht1.Cells(7 + D, K + 4) = Rz(D, 2)
      Rz(0, 1) = Rz(0, 1) + MxSx
   Next
   oSht1.Cells(7 + D, K + 3) = Rz(0, 1)
   oSht1.Cells(5, 15) = Rz(0, 1)
   oSht1.Cells(5, 16) = tCnt

   Application.ScreenUpdating = True
End Sub


Public Sub DisplayAntiDesign()
   Dim Max, MxDim, D, H, ID


   Dim Des(), Rz()
   Dim NB As Integer

   Application.ScreenUpdating = False

   Set oSht1 = ActiveWorkbook.Worksheets("Input")
   V = oSht1.Range("A3")
   K = oSht1.Range("B3")
   B = oSht1.Range("E3")



   Des = Range("B8").Resize(B, K).value
   Call DisplayTitles(1)


   Max = 3
   MxDim = B: If V > MxDim Then MxDim = V
   oSht1.Range(Cells(8, K + 3), Cells(8 + MxDim + 1, K + 30)).Delete

   ReDim Rz(MxDim, Max)

   For D = 1 To B
      For H = 1 To K
         NB = Des(D, H)
         ID = Rz(NB, 0) + 1
         If ID > Max Then
            Max = ID
            ReDim Preserve Rz(MxDim, Max)
         End If

         Rz(NB, ID) = D
         Rz(NB, 0) = ID

      Next H
   Next D

   'oSht1.Range(Cells(8, K + 4), Cells(8, K + 4)).Resize(V, Max).Value = RZ

   For D = 1 To V
      For H = 1 To Max
         oSht1.Cells(7 + D, K + 2 + H) = Rz(D, H)
      Next
   Next


   Application.ScreenUpdating = True
End Sub



Public Sub DisplayArrays()
   Dim x, Min, Max
   Dim xAR()
   Dim D%, H%, D2%, H2%, NB%, NB1%, NB2%


   scrOF
   ReadData

   MyDesign = Range("B8").Resize(B, K).value

   oSht4.Select
   Range(Cells(1, 1), Cells(2500, 250)).Delete
   On Error Resume Next

   'Horizontal Titles
   x = B: If V > x Then x = V
   For H = 1 To x
      Cells(1, H + 1) = H
   Next

   'Vertical Titles 1
   For H = 1 To V
      Cells(H + 1, 1) = H
   Next

   'Vertical Titles 2
   D = 3 + V
   For H = 1 To B
      Cells(H + D, 1) = H
   Next

   'Display Design
   ReDim Des(1 To V, 1 To V)
   Min = 999
   Max = 0
   For D = 1 To B
      For H = 1 To K
         NB1 = MyDesign(D, H)
         For H2 = H + 1 To K
            NB2 = MyDesign(D, H2)
            Des(NB1, NB2) = Des(NB1, NB2) + 1
            Des(NB2, NB1) = Des(NB2, NB1) + 1
            If Des(NB1, NB2) + 1 > Max Then Max = Des(NB1, NB2) + 1
         Next

      Next H
   Next D
   Range("B2").Resize(V, V).value = Des



   ReDim xAR(1 To V + 1, 0 To Max)

   For D = 1 To V
      For H = 1 To V
         If D <> H Then
            NB = Des(D, H)
            If NB > 0 Then
               xAR(D, NB) = xAR(D, NB) + 1
               xAR(V + 1, NB) = xAR(V + 1, NB) + 1
            End If
         End If
      Next
      For H = 1 To Max
         xAR(D, 0) = xAR(D, 0) + xAR(D, H) * H
      Next
      xAR(V + 1, 0) = xAR(V + 1, 0) + xAR(D, 0)


   Next

   Range(Cells(2, 3 + V), Cells(2, 3 + V)).Resize(V + 1, Max).value = xAR


   'Display Anti-Design
   ReDim Des(1 To B, 1 To B)
   Max = 0
   For D = 1 To B
      ReDim xAR(V)
      For H = 1 To K
         NB1 = MyDesign(D, H)
         xAR(NB1) = 1
      Next

      For D2 = D + 1 To B
         For H2 = 1 To K
            NB2 = MyDesign(D2, H2)
            If xAR(NB2) = 1 Then
               Des(D, D2) = Des(D, D2) + 1
               Des(D2, D) = Des(D2, D) + 1
               If Des(D, D2) + 1 > Max Then Max = Des(D, D2) + 1
            End If
         Next H2
      Next D2

   Next D

   D = 4 + V
   Range(Cells(D, 2), Cells(D, 2)).Resize(B, B).value = Des



   ReDim xAR(1 To B + 1, 0 To Max)
   For D = 1 To B
      For H = 1 To B
         If D <> H Then
            NB = Des(D, H)
            If NB > 0 Then
               xAR(D, NB) = xAR(D, NB) + 1
               xAR(B + 1, NB) = xAR(B + 1, NB) + 1
            End If
         End If
      Next
      For H = 1 To Max
         xAR(D, 0) = xAR(D, 0) + xAR(D, H) * H
      Next
      xAR(B + 1, 0) = xAR(B + 1, 0) + xAR(D, 0)
   Next

   D = 4 + V
   Range(Cells(D, 3 + B), Cells(D, 3 + B)).Resize(B + 1, Max).value = xAR

   oSht4.Select
   Call AutoArange

   scrON

End Sub


Public Sub Kykles()
   Dim D, MxFr, D1, H, NB, Sx, H1, Sm, mSm

   Call ReadData
   Call SortD

   oSht1.Range(Cells(8, K + 3), Cells(8 + B, K + 30)).Delete

   MyDesign = oSht1.Range("B8").Resize(B, K).value


   For D = 1 To B
      ReDim aDummy(V)
      MxFr = 0
      For D1 = 1 To D
         For H = 1 To K
            NB = MyDesign(D1, H)
            aDummy(NB) = aDummy(NB) + 1
            If aDummy(NB) > MxFr Then MxFr = aDummy(NB)
         Next
      Next

      For H = 1 To MxFr
         Sx = 0

         For H1 = 1 To V
            If aDummy(H1) = H Then Sx = Sx + 1
         Next
         'Disply Frq
         If Sx > 0 Then
            oSht1.Cells(D + 7, K + 2 + H) = Sx

         End If
      Next H
      'Sm = Sm + Sx
      'oSht1.Cells(D + 7, k + 2 + H) = Sm
   Next D

   mSm = 0
   For H = 1 To MxFr
      Sm = 0
      For D = 1 To B
         Sx = oSht1.Cells(D + 7, K + 2 + H)
         Sm = Sm + Sx
      Next D
      oSht1.Cells(D + 7, K + 2 + H) = Sm
      mSm = mSm + Sm
      If H = MxFr Then Exit For
   Next H
   oSht1.Cells(D + 7, K + 2) = mSm

End Sub


Sub MakeCobinations(Start As Long, n As Long, K As Long, maxk As Long)
   Dim I As Long

   If K > maxk Then
      ComboIndex = ComboIndex + 1
      'For i = 1 To maxk
      '   arrRows(RowIndex, i) = Row(i)
      'Next

      Call TestCombination


   Else
      For I = Start To n
         MyBestDes(K) = CByte(I)
         'recursively generate combinations from i+1...n
         Call MakeCobinations(I + 1, n, K + 1, maxk)
      Next
   End If
End Sub


Sub TestCombination()
   Dim D%, H%, MxSx, Sx

   MxSx = 0
   For D = 1 To B
      Sx = 0
      ReDim aSx(1 To B)
      For H = 1 To K
         If VxB(MyBestDes(H), D) = True Then
            Sx = Sx + 1
         End If
      Next
      If Sx > MxSx Then MxSx = Sx
      varArr(1, Sx) = varArr(1, Sx) + 1
      aSx(D) = Sx
   Next
   'varArr(2, MxSx) = varArr(2, MxSx) + 1



   'FIX for L>1 <<<<<=================
   'Sx = 0
   If L > 1 Then
      Sx = 0
      For H = 1 To B
         If aSx(H) >= T Then Sx = Sx + 1
      Next
      If Sx >= L Then varArr(2, MxSx) = varArr(2, MxSx) + 1
   Else
      If MxSx >= T Then varArr(2, MxSx) = varArr(2, MxSx) + 1
   End If
   ' Next



End Sub


Sub ShowMatchArray()
   Dim D%, D1%, D2%, H%, NB%, Sx, Sm
   ReDim BxV(B, V)

   For D = 1 To B
      For H = 1 To K
         NB = MyDesign(D, H)
         BxV(D, NB) = 1
      Next
   Next

   ReDim sxArr(1 To B + 1, K + 1)

   For D1 = 1 To B
      For D2 = 1 To B
         If D1 <> D2 Then
            Sx = 0
            For H = 1 To V
               If BxV(D1, H) = 1 And BxV(D2, H) = 1 Then Sx = Sx + 1
            Next
            sxArr(D1, Sx) = sxArr(D1, Sx) + 1
         End If
      Next
   Next

   oSht1.Cells(8, K + 3).Resize(B + 1, K + 1) = sxArr

   For D = 1 To B
      Sm = 0
      For H = 0 To K
         Sm = Sm + sxArr(D, H) * H
         sxArr(B + 1, H) = sxArr(B + 1, H) + sxArr(D, H)
      Next
      sxArr(D, K + 1) = Sm
   Next

   oSht1.Cells(8, K + 3).Resize(B + 1, K + 1) = sxArr


End Sub




Sub CalculateCostB(oFactor)

   Dim Mx1%, Eq1%, D%, Sx%

   ReDim SxFactor(B)
   oFactor = 0

   For D = 1 To B
      Call SxOfSetVer(D, Sx, Mx1, Eq1)
      oFactor = oFactor + Sx
      SxFactor(D) = Sx
   Next

   oFactor = oFactor + Rz(1, 2)   '= Original

   'oFactor = oFactor + ((RZ(1, 5) + RZ(2, 5)) / 2)

End Sub


Sub DisplayD_Frequency()
   Dim D%, H%, NB%
   Dim Mx, Mn

   Call ReadData
   MyDesign = oSht1.Range("B8").Resize(B, K).value
   '//Clear Areas
   Range("A7:IV64000").Select
   Selection.ClearContents
   Range("A1").Select

   'Display Titles
   Call DisplayTitles(1)
   oSht1.Cells(7, K + 3) = "Freq"
   oSht1.Cells(7, K + 4) = "Qty"
   oSht1.Cells(7, K + 5) = "NBs..."



   'Restore design
   oSht1.Range("B8").Resize(B, K).value = MyDesign

   ReDim aFrqs(V)
   Mx = 0
   Mn = 999


   For D = 1 To B
      For H = 1 To K
         NB = MyDesign(D, H)
         aFrqs(NB) = aFrqs(NB) + 1
         If aFrqs(NB) > Mx Then Mx = aFrqs(NB)
      Next
   Next

   For H = 1 To V
      If aFrqs(H) < Mn Then Mn = aFrqs(H)
   Next

   Dim Rz$, Cnt

   Cnt = 1
   For D = Mn To Mx
      Rz = "'"
      For H = 1 To V
         If aFrqs(H) = D Then
            If H < 10 Then
               Rz$ = Rz$ & "0" & Trim(Str(H))
            Else
               Rz$ = Rz$ & Trim(Str(H))
            End If
         End If
      Next
      oSht1.Cells(7 + Cnt, K + 3) = D
      oSht1.Cells(7 + Cnt, K + 4) = (Len(Rz) - 1) / 2
      oSht1.Cells(7 + Cnt, K + 5) = Rz
      Cnt = Cnt + 1

   Next



End Sub





