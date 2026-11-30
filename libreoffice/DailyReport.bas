REM Rail Test Tracker -> Daily Report (LibreOffice Calc macro)
REM In the app, tap "Copy Remaining Miles" or "Copy Miles Tested Today", switch to the
REM spreadsheet and run FillRemaining or FillTested (or tap "Copy Remaining + Tested" and
REM run FillBoth to do both blocks and the total miles tested in one step). The macro reads what is on the
REM clipboard, finds the label cells in column B, clears the old data to their right
REM (columns C and D), writes the new data, and adds rows when it does not fit.
REM Nothing is deleted from column B or from any other column.

Option Explicit

REM ---- settings you can change if your sheet changes ----
Const LABEL_COL = 1        ' column B (A=0, B=1, ...) holds the labels
Const DATA_COL = 2         ' data goes in column C and D
Const MAX_BLOCK_ROWS = 80  ' safety stop: never clear more rows than this
Const TOTAL_LABEL = "total miles left"
Const REMAINING_LABEL = "range of miles left"
Const TESTED_LABEL = "range of miles tested"
Const MILES_LABEL = "miles tested today"   ' must match the whole label (ignoring the colon)

Sub FillRemaining
  Show ApplyText("remaining", GetClipboardText())
End Sub

Sub FillTested
  Show ApplyText("tested", GetClipboardText())
End Sub

Sub FillBoth
  Show ApplyBoth(GetClipboardText())
End Sub

Sub Show(sMsg As String)
  If Left(sMsg, 5) = "ERROR" Or Left(sMsg, 4) = "NOTE" Then
    MsgBox sMsg, 48, "Daily report"
  Else
    MsgBox sMsg, 64, "Daily report"
  End If
End Sub

Function GetClipboardText() As String
  Dim oClip As Object, oContents As Object, aFlavors As Variant, i As Long
  GetClipboardText = ""
  oClip = CreateUnoService("com.sun.star.datatransfer.clipboard.SystemClipboard")
  oContents = oClip.getContents()
  aFlavors = oContents.getTransferDataFlavors()
  For i = LBound(aFlavors) To UBound(aFlavors)
    If aFlavors(i).MimeType = "text/plain;charset=utf-16" Then
      GetClipboardText = oContents.getTransferData(aFlavors(i))
      Exit Function
    End If
  Next i
  ' fallback: any other plain-text flavor
  For i = LBound(aFlavors) To UBound(aFlavors)
    If Left(aFlavors(i).MimeType, 10) = "text/plain" Then
      GetClipboardText = oContents.getTransferData(aFlavors(i))
      Exit Function
    End If
  Next i
End Function

REM Splits copied text into the total lines (aSum) and the body lines (aBody).
Sub ParseLines(sText As String, aSum() As String, nSum As Long, aBody() As String, nBody As Long, bBracket As Boolean)
  Dim aLines() As String, i As Long, k As Long
  nSum = 0: nBody = 0: bBracket = False
  ReDim aSum(0)
  ReDim aBody(0)
  sText = Replace(sText, Chr(13) & Chr(10), Chr(10))
  sText = Replace(sText, Chr(13), Chr(10))
  If Len(Replace(Replace(sText, Chr(9), ""), Chr(10), "")) = 0 Then Exit Sub
  aLines = Split(sText, Chr(10))
  ' drop trailing empty lines
  k = UBound(aLines)
  Do While k >= 0
    If Len(Replace(aLines(k), Chr(9), "")) > 0 Then Exit Do
    k = k - 1
  Loop
  If k < 0 Then Exit Sub
  ReDim aSum(k)
  ReDim aBody(k)
  i = 0
  ' leading "Name: total plus ..." lines are the total lines
  Do While i <= k
    If IsTotalLine(aLines(i)) Then
      aSum(nSum) = aLines(i): nSum = nSum + 1: i = i + 1
    Else
      Exit Do
    End If
  Loop
  ' skip the blank spacer row(s) between the totals and the first subdivision
  Do While i <= k
    If Len(Replace(aLines(i), Chr(9), "")) = 0 And nSum > 0 And nBody = 0 Then
      i = i + 1
    Else
      Exit Do
    End If
  Loop
  For i = i To k
    aBody(nBody) = aLines(i): nBody = nBody + 1
    If InStr(aLines(i), "[") > 0 Then bBracket = True
  Next i
End Sub

Function WriteRemaining(aSum() As String, nSum As Long, aBody() As String, nBody As Long) As String
  Dim sMsg As String
  sMsg = WriteBlock(TOTAL_LABEL, REMAINING_LABEL, aSum, nSum, True, 0)
  If Left(sMsg, 5) <> "ERROR" Then
    ' leave one empty row under the last remaining-miles item
    sMsg = sMsg & Chr(10) & WriteBlock(REMAINING_LABEL, "", aBody, nBody, False, 1)
  End If
  WriteRemaining = sMsg
End Function

REM Handles one kind of copied data ("remaining" or "tested") and writes it to the sheet.
REM Returns a short message (shown to the user by the macros above).
Function ApplyText(sKind As String, sText As String) As String
  Dim aSum() As String, aBody() As String, nSum As Long, nBody As Long, bBracket As Boolean
  If Len(Trim(sText)) = 0 Then
    ApplyText = "NOTE: The clipboard is empty. Tap a Copy button in the app first."
    Exit Function
  End If
  ParseLines sText, aSum, nSum, aBody, nBody, bBracket
  If nSum = 0 And nBody = 0 Then
    ApplyText = "NOTE: The clipboard has nothing to write."
    Exit Function
  End If
  ' guard against sending the wrong kind of data to the wrong block
  If sKind = "remaining" And nSum = 0 And Not bBracket Then
    ApplyText = "NOTE: That does not look like Remaining Miles data. Tap 'Copy Remaining Miles' in the app first."
    Exit Function
  End If
  If sKind = "tested" And (nSum > 0 Or bBracket) Then
    ApplyText = "NOTE: That looks like Remaining Miles data. Tap 'Copy Miles Tested Today' in the app first."
    Exit Function
  End If
  If sKind = "remaining" Then
    ApplyText = WriteRemaining(aSum, nSum, aBody, nBody)
  Else
    ApplyText = WriteBlock(TESTED_LABEL, "", aBody, nBody, False, 0)
  End If
End Function

REM Handles the combined copy ("Copy Remaining + Tested" in the app): remaining block,
REM tested block and the total miles tested today, all in one go. A section that is empty
REM in the app clears its block in the sheet.
Function ApplyBoth(sText As String) As String
  Dim aL() As String, i As Long, sec As String, sRem As String, sTes As String, sMiles As String, sHead As String
  Dim aSum() As String, aBody() As String, nSum As Long, nBody As Long, bBracket As Boolean
  Dim bOk As Boolean, sMsg As String, sPart As String
  sText = Replace(sText, Chr(13) & Chr(10), Chr(10))
  sText = Replace(sText, Chr(13), Chr(10))
  aL = Split(sText, Chr(10))
  sec = "": bOk = False
  For i = 0 To UBound(aL)
    Select Case Trim(aL(i))
      Case "#RTT-BOTH"
        bOk = True
      Case "#REMAINING"
        sec = "R"
      Case "#TESTED"
        sec = "T"
      Case "#MILES"
        sec = "M"
      Case "#TRUCK"
        sec = "K"
      Case "#END"
        sec = ""
      Case Else
        If sec = "K" Then sHead = sHead & Trim(aL(i))
        If sec = "R" Then sRem = sRem & aL(i) & Chr(10)
        If sec = "T" Then sTes = sTes & aL(i) & Chr(10)
        If sec = "M" Then sMiles = sMiles & Trim(aL(i))
    End Select
  Next i
  If Not bOk Then
    ApplyBoth = "NOTE: That is not the combined data. Tap 'Copy Remaining + Tested' in the app first."
    Exit Function
  End If

  ParseLines sRem, aSum, nSum, aBody, nBody, bBracket
  sMsg = WriteRemaining(aSum, nSum, aBody, nBody)
  If Left(sMsg, 5) = "ERROR" Then
    ApplyBoth = sMsg
    Exit Function
  End If
  ParseLines sTes, aSum, nSum, aBody, nBody, bBracket
  sPart = WriteBlock(TESTED_LABEL, "", aBody, nBody, False, 0)
  sMsg = sMsg & Chr(10) & sPart
  If Len(sMiles) > 0 Then sMsg = sMsg & Chr(10) & SetMiles(sMiles)
  If Len(sHead) > 0 Then sMsg = sMsg & Chr(10) & SetHeader(sHead)
  ApplyBoth = sMsg
End Function

REM Puts the truck number and date (e.g. "SRS 864 10/12/2026") in the merged cell C3:D3 of the
REM sheet that is showing. Rows inserted lower down never move this cell.
Function SetHeader(sVal As String) As String
  Dim oSheet As Object, oRange As Object
  oSheet = ThisComponent.CurrentController.ActiveSheet
  oRange = oSheet.getCellRangeByPosition(2, 2, 3, 2)
  oRange.merge(False)
  oSheet.getCellByPosition(3, 2).String = ""
  oSheet.getCellByPosition(2, 2).String = sVal
  oRange.merge(True)
  SetHeader = "Set C3:D3 to '" & sVal & "'."
End Function

REM Puts the total miles tested today in the cell to the right of the "Miles Tested Today:" label.
Function SetMiles(sVal As String) As String
  Dim oSheets As Object, oSheet As Object, s As Long, r As Long, nLast As Long, nRow As Long
  oSheets = ThisComponent.Sheets
  nRow = -1
  For s = 0 To oSheets.Count - 1
    oSheet = oSheets.getByIndex(s)
    nLast = LastUsedRow(oSheet)
    For r = 0 To nLast
      If NormText(oSheet.getCellByPosition(LABEL_COL, r).String) = MILES_LABEL Then
        nRow = r: Exit For
      End If
    Next r
    If nRow >= 0 Then Exit For
  Next s
  If nRow < 0 Then
    SetMiles = "ERROR: could not find the 'Miles Tested Today:' label in column B."
    Exit Function
  End If
  oSheet.getCellByPosition(DATA_COL, nRow).Value = Val(sVal)
  SetMiles = "Set miles tested today to " & sVal & " (row " & (nRow + 1) & ")."
End Function

REM A total line looks like "Cascade: 94.3 plus sidings" with nothing in the 2nd column.
Function IsTotalLine(s As String) As Boolean
  Dim aCells() As String, sFirst As String, p As Long, sRest As String
  IsTotalLine = False
  aCells = Split(s, Chr(9))
  If UBound(aCells) >= 1 Then
    If Len(Trim(aCells(1))) > 0 Then Exit Function
  End If
  sFirst = Trim(aCells(0))
  p = InStr(sFirst, ": ")
  If p < 2 Then Exit Function
  sRest = Trim(Mid(sFirst, p + 2))
  If Len(sRest) = 0 Then Exit Function
  If InStr("0123456789", Left(sRest, 1)) = 0 Then Exit Function
  IsTotalLine = True
End Function

REM A subdivision heading: ALL CAPS in the first cell and nothing in the second.
Function IsTitleLine(s As String) As Boolean
  Dim aCells() As String, sFirst As String
  IsTitleLine = False
  aCells = Split(s, Chr(9))
  If UBound(aCells) >= 1 Then
    If Len(Trim(aCells(1))) > 0 Then Exit Function
  End If
  sFirst = Trim(aCells(0))
  If Len(sFirst) = 0 Then Exit Function
  If InStr(sFirst, "[") > 0 Then Exit Function
  If UCase(sFirst) = sFirst And LCase(sFirst) <> sFirst Then IsTitleLine = True
End Function

Function NormText(s As String) As String
  Dim t As String
  t = LCase(Trim(s))
  t = Replace(t, ":", " ")
  t = Replace(t, Chr(160), " ")
  Do While InStr(t, "  ") > 0
    t = Replace(t, "  ", " ")
  Loop
  NormText = Trim(t)
End Function

REM Row index (0-based) of the first label containing sNeedle in column B, or -1.
Function FindLabelRow(oSheet As Object, sNeedle As String, nFrom As Long) As Long
  Dim oCur As Object, nLast As Long, r As Long
  oCur = oSheet.createCursor()
  oCur.gotoEndOfUsedArea(False)
  nLast = oCur.RangeAddress.EndRow
  FindLabelRow = -1
  For r = nFrom To nLast
    If InStr(NormText(oSheet.getCellByPosition(LABEL_COL, r).String), sNeedle) > 0 Then
      FindLabelRow = r
      Exit Function
    End If
  Next r
End Function

Function LastUsedRow(oSheet As Object) As Long
  Dim oCur As Object
  oCur = oSheet.createCursor()
  oCur.gotoEndOfUsedArea(False)
  LastUsedRow = oCur.RangeAddress.EndRow
End Function

REM Fills one block. sStart = label text the block starts at; sEnd = label text where it
REM ends ("" = up to the next non-empty cell in column B, or the end of the sheet).
REM nPad = number of empty rows to keep free under the last written row.
Function WriteBlock(sStart As String, sEnd As String, aRows() As String, nRows As Long, bMergeAll As Boolean, nPad As Long) As String
  Dim oSheet As Object, oSheets As Object, nStart As Long, nEnd As Long, nLast As Long
  Dim s As Long, r As Long, nHeight As Long, nExtra As Long, aCells() As String
  Dim oRange As Object, oCell As Object

  oSheets = ThisComponent.Sheets
  nStart = -1
  For s = 0 To oSheets.Count - 1
    r = FindLabelRow(oSheets.getByIndex(s), sStart, 0)
    If r >= 0 Then
      oSheet = oSheets.getByIndex(s): nStart = r: Exit For
    End If
  Next s
  If nStart < 0 Then
    WriteBlock = "ERROR: could not find a label containing '" & sStart & "' in column B."
    Exit Function
  End If

  nLast = LastUsedRow(oSheet)
  nEnd = -1
  If Len(sEnd) > 0 Then
    r = FindLabelRow(oSheet, sEnd, nStart + 1)
    If r > nStart Then nEnd = r
  End If
  If nEnd < 0 Then
    For r = nStart + 1 To nLast
      If Len(Trim(oSheet.getCellByPosition(LABEL_COL, r).String)) > 0 Then nEnd = r: Exit For
    Next r
  End If
  If nEnd < 0 Then nEnd = nLast + 1
  nHeight = nEnd - nStart
  If nHeight > MAX_BLOCK_ROWS Then
    WriteBlock = "ERROR: the block under '" & sStart & "' looks too tall (" & nHeight & " rows). Nothing was changed."
    Exit Function
  End If

  ' add whole rows if the data does not fit (new rows copy the look of the row above)
  If nRows + nPad > nHeight Then
    nExtra = nRows + nPad - nHeight
    oSheet.Rows.insertByIndex(nEnd, nExtra)
    nEnd = nEnd + nExtra
    nHeight = nHeight + nExtra
  End If
  If nHeight < 1 Then nHeight = 1

  ' clear the old data (columns C and D only). Only the rows that get new text are unmerged:
  ' leftover rows keep whatever merging you gave them (e.g. a merged blank row under the total).
  oRange = oSheet.getCellRangeByPosition(DATA_COL, nStart, DATA_COL + 1, nStart + nHeight - 1)
  If nRows > 0 Then oSheet.getCellRangeByPosition(DATA_COL, nStart, DATA_COL + 1, nStart + nRows - 1).merge(False)
  oRange.clearContents(1 + 2 + 4 + 16)   ' values, dates, strings, formulas
  oRange.CharWeight = 100                ' normal
  oRange.CharUnderline = 0               ' none

  For r = 0 To nRows - 1
    aCells = Split(aRows(r), Chr(9))
    oCell = oSheet.getCellByPosition(DATA_COL, nStart + r)
    If UBound(aCells) >= 0 Then oCell.String = Trim(aCells(0))
    If UBound(aCells) >= 1 Then oSheet.getCellByPosition(DATA_COL + 1, nStart + r).String = Trim(aCells(1))
    If bMergeAll Then
      oSheet.getCellRangeByPosition(DATA_COL, nStart + r, DATA_COL + 1, nStart + r).merge(True)
    ElseIf IsTitleLine(aRows(r)) Then
      oCell.CharWeight = 150             ' bold
      oCell.CharUnderline = 1            ' single
    End If
  Next r
  NormalizeBorders oSheet, nStart, nEnd - 1
  WriteBlock = "Wrote " & nRows & " rows next to '" & sStart & "' (row " & (nStart + 1) & ")."
End Function

REM Rows inserted into the block copy the look of the row above, so heavy lines can pile up
REM between the rows over time. Inside the block, any heavy horizontal line (columns A-D)
REM is set back to a thin line. The top of the first row and the bottom of the last row
REM (the frame around the block) are left exactly as they are.
Sub NormalizeBorders(oSheet As Object, nFirst As Long, nLast As Long)
  Dim r As Long, c As Long, b As Object, oCell As Object
  For r = nFirst To nLast - 1
    For c = 0 To 3
      oCell = oSheet.getCellByPosition(c, r)
      b = oCell.BottomBorder
      If b.OuterLineWidth + b.InnerLineWidth + b.LineDistance > 40 Then
        b.LineStyle = 0: b.LineWidth = 26: b.OuterLineWidth = 26: b.InnerLineWidth = 0: b.LineDistance = 0
        oCell.BottomBorder = b
      End If
      oCell = oSheet.getCellByPosition(c, r + 1)
      b = oCell.TopBorder
      If b.OuterLineWidth + b.InnerLineWidth + b.LineDistance > 40 Then
        b.LineStyle = 0: b.LineWidth = 26: b.OuterLineWidth = 26: b.InnerLineWidth = 0: b.LineDistance = 0
        oCell.TopBorder = b
      End If
    Next c
  Next r
End Sub
