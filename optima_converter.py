import re
import statistics
from datetime import date, datetime, time as dt_time, timedelta
from io import BytesIO

import openpyxl
import streamlit as st
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ==============================================================================
# STREAMLIT PAGE CONFIG
# ==============================================================================
st.set_page_config(
    page_title="OPTIMA Master Database Builder",
    page_icon="📊",
    layout="centered",
)
st.write("""
```
Option Explicit

Private Const SHEET_PWD As String = "optima"
Private Const DEFAULT_OPT_SITE As String = "10"

Public Sub SaveMasterEntryUpdates()
    Dim wsM As Worksheet, wsP As Worksheet, wsV As Worksheet, wsL As Worksheet, wsC As Worksheet, wsLst As Worksheet
    Set wsM = ThisWorkbook.Sheets("Master_Entry")
    Set wsP = ThisWorkbook.Sheets("Participants")
    Set wsV = ThisWorkbook.Sheets("Clinical_Visits")
    Set wsL = ThisWorkbook.Sheets("Lab_Samples")
    Set wsC = ThisWorkbook.Sheets("CFT_Tracking")
    Set wsLst = ThisWorkbook.Sheets("Validation_Lists")

    Dim origC3 As Variant, origC4 As Variant, origC6 As Variant
    origC3 = wsM.Range("C3").Value
    origC4 = wsM.Range("C4").Value
    origC6 = wsM.Range("C6").Value

    Dim optID As String, urnVal As String, tpVal As String, lastNameSearch As String
    optID = Trim(CStr(wsM.Range("C5").Value))
    urnVal = Trim(CStr(wsM.Range("E5").Value))
    tpVal = Trim(CStr(origC6))
    If Trim(CStr(origC3)) = "" And Trim(CStr(origC4)) <> "" And Not IsNumeric(Trim(CStr(origC4))) Then
        lastNameSearch = Trim(CStr(origC4))
    Else
        lastNameSearch = ""
    End If

    Dim r As Long, pendingCount As Long
    pendingCount = 0
    For r = 9 To 67
        If Not IsLockedMasterRow(r) Then
            If Trim(CStr(wsM.Range("E" & r).Value)) <> "" Then pendingCount = pendingCount + 1
        End If
    Next r

    If pendingCount = 0 Then
        MsgBox "No new values entered in Column E.", vbInformation, "Nothing to Save"
        wsM.Activate
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo ErrHandler

    Dim mProt As Boolean, abortSave As Boolean
    Dim savedCount As Long, errCount As Long
    mProt = wsM.ProtectContents
    abortSave = False
    savedCount = 0: errCount = 0
    If mProt Then wsM.Unprotect Password:=SHEET_PWD
    wsM.Range("F9:F67").ClearContents

    Dim pRow As Long, vRow As Long, lRow As Long, cRow As Long
    Dim createdP As Long, createdV As Long, createdL As Long, createdC As Long
    Dim wasCreated As Boolean
    pRow = 0: vRow = 0: lRow = 0: cRow = 0
    createdP = 0: createdV = 0: createdL = 0: createdC = 0

    If optID <> "" Or urnVal <> "" Or lastNameSearch <> "" Then
        pRow = FindParticipantRow(wsP, optID, urnVal, lastNameSearch)
    End If

    ' Do not allow an invalid/unlisted value in C3 to create a new participant
    If Trim(CStr(origC3)) <> "" And pRow = 0 Then
        MsgBox "OPT ID '" & Trim(CStr(origC3)) & "' was not found in Participants. Please select an existing OPT ID from the C3 dropdown, or clear C3 & C4 to add a new participant.", vbExclamation, "Invalid OPT ID"
        abortSave = True
        GoTo CleanExit
    End If

    Dim rawEnteredOPT As String, enteredOPT As String
    rawEnteredOPT = Trim(CStr(wsM.Range("E9").Value))
    If UCase(rawEnteredOPT) = "CLEAR" Or UCase(rawEnteredOPT) = "[CLEAR]" Then
        enteredOPT = ""
    ElseIf rawEnteredOPT <> "" Then
        enteredOPT = NormalizeOptId(rawEnteredOPT)
        If enteredOPT = "" Then
            wsM.Range("F9").Value = "ERR: Invalid OPT Number (enter digits e.g. 532/1000 or OPT-XX-XXX)"
            errCount = errCount + 1
            abortSave = True
            GoTo CleanExit
        ElseIf UCase(rawEnteredOPT) <> enteredOPT Then
            wsM.Range("E9").Value = enteredOPT
        End If
    End If

    If pRow = 0 Then
        Dim newURN As String, newLName As String
        newLName = Trim(CStr(wsM.Range("E10").Value))
        newURN = Trim(CStr(wsM.Range("E12").Value))
        If newURN = "" And IsNumeric(urnVal) Then newURN = urnVal

        If newURN <> "" Or newLName <> "" Or enteredOPT <> "" Then
            If MsgBox("No matching participant found. Add a NEW participant to Participants?", vbYesNo + vbQuestion, "Add New Participant") = vbYes Then
                Dim createOPT As String
                ' Only use E9 (enteredOPT) — never create an OPT ID from C3/C5
                createOPT = enteredOPT
                pRow = CreateNewParticipantRow(wsP, createOPT, newURN)
                createdP = pRow
                If createOPT <> "" Then
                    optID = createOPT
                    AddOptToValidationList createOPT
                    wsM.Range("C3").Value = createOPT
                    wsM.Range("C4").ClearContents
                ElseIf newURN <> "" Then
                    wsM.Range("C3").ClearContents
                    If IsNumeric(newURN) Then wsM.Range("C4").Value = CLng(newURN) Else wsM.Range("C4").Value = newURN
                End If
                urnVal = newURN
            End If
        End If
    End If

    ' Stage undo snapshot in memory; only commit snapshot if savedCount > 0
    Dim undoArr(1 To 70, 1 To 6) As Variant

    For r = 9 To 67
        If IsLockedMasterRow(r) Then GoTo NextRow
        Dim rawVal As Variant, sRaw As String
        rawVal = wsM.Range("E" & r).Value
        sRaw = Trim(CStr(rawVal))
        If sRaw = "" Then GoTo NextRow

        Dim isClearCmd As Boolean
        isClearCmd = (UCase(sRaw) = "CLEAR" Or UCase(sRaw) = "[CLEAR]")

        Dim targetSheet As String, targetCol As String, isDateField As Boolean, isDateTimeField As Boolean
        GetTargetMapping r, targetSheet, targetCol, isDateField, isDateTimeField
        If targetSheet = "" Then GoTo NextRow

        Dim writeVal As Variant
        If isClearCmd Then
            writeVal = Empty
        ElseIf isDateField Then
            writeVal = ParseDateDDMMYYYY(rawVal)
            If IsError(writeVal) Then
                wsM.Range("F" & r).Value = "ERR: Invalid date (use DD-MM-YYYY)"
                errCount = errCount + 1
                GoTo NextRow
            End If
        ElseIf r = 51 Or r = 52 Or r = 55 Then
            writeVal = NormalizeTimeNoColon(rawVal)
            If IsError(writeVal) Then
                wsM.Range("F" & r).Value = "ERR: Invalid time (use HHMM or HH:MM)"
                errCount = errCount + 1
                GoTo NextRow
            End If
        Else
            writeVal = rawVal
        End If

        Dim prevVal As Variant
        Select Case targetSheet
            Case "Participants"
                If pRow = 0 Then
                    wsM.Range("F" & r).Value = "ERR: Select patient or enter Name/URN to add"
                    errCount = errCount + 1
                Else
                    If r = 9 And Not isClearCmd Then
                        Dim normOpt As String
                        normOpt = NormalizeOptId(writeVal)
                        If normOpt = "" Then
                            wsM.Range("F" & r).Value = "ERR: Invalid OPT Number (enter digits or OPT-XX-XXX)"
                            errCount = errCount + 1
                            GoTo NextRow
                        End If
                        writeVal = normOpt
                        rawVal = normOpt
                        optID = normOpt
                        AddOptToValidationList optID
                        wsM.Range("C3").Value = optID
                        wsM.Range("C4").ClearContents
                    End If

                    prevVal = wsP.Range(targetCol & pRow).Value
                    If isClearCmd Then
                        ClearCellSafe wsP, pRow, targetCol
                        wsM.Range("F" & r).Value = "OK - Cleared"
                    Else
                        WriteCellSafe wsP, pRow, targetCol, writeVal, isDateField, isDateTimeField
                        wsM.Range("F" & r).Value = "OK"
                    End If
                    savedCount = savedCount + 1
                    RecordUndoItem undoArr, savedCount, r, "Participants", pRow, targetCol, prevVal, rawVal
                    wsM.Range("E" & r).ClearContents
                End If

            Case "Clinical_Visits"
                If optID = "" Then
                    wsM.Range("F" & r).Value = "ERR: Clinical_Visits requires OPT_ID"
                    errCount = errCount + 1
                Else
                    If vRow = 0 Then
                        vRow = FindOrCreateVisitRow(wsV, optID, wasCreated)
                        If wasCreated Then createdV = vRow
                    End If
                    prevVal = wsV.Range(targetCol & vRow).Value
                    If isClearCmd Then
                        ClearCellSafe wsV, vRow, targetCol
                        wsM.Range("F" & r).Value = "OK - Cleared"
                    Else
                        WriteCellSafe wsV, vRow, targetCol, writeVal, isDateField, isDateTimeField
                        wsM.Range("F" & r).Value = "OK"
                    End If
                    savedCount = savedCount + 1
                    RecordUndoItem undoArr, savedCount, r, "Clinical_Visits", vRow, targetCol, prevVal, rawVal
                    wsM.Range("E" & r).ClearContents
                End If

            Case "Lab_Samples"
                If optID = "" Or (tpVal <> "1" And tpVal <> "2" And tpVal <> "3") Then
                    wsM.Range("F" & r).Value = "ERR: Lab_Samples requires OPT_ID & Timepoint 1-3"
                    errCount = errCount + 1
                Else
                    If lRow = 0 Then
                        lRow = FindOrCreateLabRow(wsL, optID, CLng(tpVal), wasCreated)
                        If wasCreated Then createdL = lRow
                    End If
                    prevVal = wsL.Range(targetCol & lRow).Value
                    If isClearCmd Then
                        ClearCellSafe wsL, lRow, targetCol
                        wsM.Range("F" & r).Value = "OK - Cleared"
                    Else
                        WriteCellSafe wsL, lRow, targetCol, writeVal, isDateField, isDateTimeField, (r = 51 Or r = 52 Or r = 55)
                        wsM.Range("F" & r).Value = "OK"
                    End If
                    savedCount = savedCount + 1
                    RecordUndoItem undoArr, savedCount, r, "Lab_Samples", lRow, targetCol, prevVal, rawVal
                    wsM.Range("E" & r).ClearContents
                End If

            Case "CFT_Tracking"
                If optID = "" Then
                    wsM.Range("F" & r).Value = "ERR: CFT_Tracking requires OPT_ID"
                    errCount = errCount + 1
                Else
                    If cRow = 0 Then
                        cRow = FindOrCreateCftRow(wsC, optID, wasCreated)
                        If wasCreated Then createdC = cRow
                    End If
                    prevVal = wsC.Range(targetCol & cRow).Value
                    If isClearCmd Then
                        ClearCellSafe wsC, cRow, targetCol
                        wsM.Range("F" & r).Value = "OK - Cleared"
                    Else
                        WriteCellSafe wsC, cRow, targetCol, writeVal, isDateField, isDateTimeField
                        wsM.Range("F" & r).Value = "OK"
                    End If
                    savedCount = savedCount + 1
                    RecordUndoItem undoArr, savedCount, r, "CFT_Tracking", cRow, targetCol, prevVal, rawVal
                    wsM.Range("E" & r).ClearContents
                End If
        End Select

NextRow:
    Next r

    ' Sort non-override Lab_Samples rows at the bottom by Date then Time and sync Undo row numbers
    If lRow > 0 Then
        SortLabSamplesByDateTime
        If savedCount > 0 Then
            Dim postSortLRow As Long, uIdx As Long
            postSortLRow = FindLabRowByOptTp(wsL, optID, CLng(tpVal))
            If postSortLRow > 0 Then
                If createdL > 0 Then createdL = postSortLRow
                For uIdx = 1 To savedCount
                    If undoArr(uIdx, 2) = "Lab_Samples" Then undoArr(uIdx, 3) = postSortLRow
                Next uIdx
            End If
        End If
    End If

    ' Persist undo snapshot into hidden Validation_Lists!L1:U70
    If savedCount > 0 Then
        wsLst.Range("L1:U70").ClearContents
        wsLst.Range("L1").Value = Now
        wsLst.Range("M1").Value = optID
        wsLst.Range("N1").Value = urnVal
        wsLst.Range("O1").Value = origC6
        wsLst.Range("P1").Value = createdP
        wsLst.Range("Q1").Value = createdV
        wsLst.Range("R1").Value = createdL
        wsLst.Range("S1").Value = createdC
        wsLst.Range("T1").Value = origC3
        wsLst.Range("U1").Value = origC4

        Dim i As Long
        For i = 1 To savedCount
            wsLst.Cells(i + 1, "L").Value = undoArr(i, 1)
            wsLst.Cells(i + 1, "M").Value = undoArr(i, 2)
            wsLst.Cells(i + 1, "N").Value = undoArr(i, 3)
            wsLst.Cells(i + 1, "O").Value = undoArr(i, 4)
            wsLst.Cells(i + 1, "P").Value = undoArr(i, 5)
            wsLst.Cells(i + 1, "Q").Value = undoArr(i, 6)
        Next i
    End If

    Application.Calculate

CleanExit:
    If mProt Then wsM.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
    wsM.Activate
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If Not abortSave Then
        If errCount > 0 Then
            MsgBox savedCount & " saved, " & errCount & " error(s). See Column F on Master_Entry.", vbExclamation, "Save Complete (With Errors)"
        Else
            MsgBox savedCount & " field(s) saved successfully. See Column F.", vbInformation, "Save Complete"
        End If
    End If
    Exit Sub

ErrHandler:
    errCount = errCount + 1
    If r >= 9 And r <= 67 Then wsM.Range("F" & r).Value = "ERR: " & Err.Description
    Resume CleanExit
End Sub

Private Sub AddOptToValidationList(ByVal newOpt As String)
    If Trim(newOpt) = "" Then Exit Sub
    Dim wsLst As Worksheet, lastR As Long, r As Long
    Set wsLst = ThisWorkbook.Sheets("Validation_Lists")
    lastR = wsLst.Cells(wsLst.Rows.Count, "F").End(xlUp).Row
    For r = 2 To lastR
        If UCase(Trim(CStr(wsLst.Cells(r, "F").Value))) = UCase(Trim(newOpt)) Then Exit Sub
    Next r
    lastR = lastR + 1
    wsLst.Cells(lastR, "F").Value = Trim(newOpt)

    Dim wsM As Worksheet, wasProt As Boolean
    Set wsM = ThisWorkbook.Sheets("Master_Entry")
    wasProt = wsM.ProtectContents
    If wasProt Then wsM.Unprotect Password:=SHEET_PWD
    On Error Resume Next
    With wsM.Range("C3").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=Validation_Lists!$F$2:$F$" & lastR
        .IgnoreBlank = True
        .InCellDropdown = True
        .ErrorTitle = "Select Existing OPT ID"
        .ErrorMessage = "Please select an existing OPT ID from the dropdown list."
        .ShowError = True
    End With
    On Error GoTo 0
    If wasProt Then wsM.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
End Sub

Public Function NormalizeOptId(ByVal rawInput As Variant) As String
    Dim s As String
    s = UCase(Trim(CStr(rawInput)))
    If s = "" Then Exit Function

    Dim numVal As Long, numFormatted As String

    ' Already OPT-XX-XXX... (3 to 6 digits after second dash)
    If Len(s) >= 10 And Len(s) <= 13 And Left(s, 4) = "OPT-" And Mid(s, 7, 1) = "-" Then
        Dim fullNum As String
        fullNum = Mid(s, 8)
        If IsAllDigits(Mid(s, 5, 2)) And IsAllDigits(fullNum) And CLng(fullNum) >= 1 Then
            NormalizeOptId = s
            Exit Function
        End If
    End If

    ' Short site-number XX-XXX... (e.g. 10-1000 -> OPT-10-1000)
    Dim dashPos As Long
    dashPos = InStr(s, "-")
    If dashPos > 1 Then
        Dim sitePart As String, numPart As String
        sitePart = Left(s, dashPos - 1)
        numPart = Mid(s, dashPos + 1)
        If IsAllDigits(sitePart) And Len(sitePart) <= 2 And IsAllDigits(numPart) And Len(numPart) >= 1 And Len(numPart) <= 6 Then
            numVal = CLng(numPart)
            If numVal >= 1 Then
                numFormatted = IIf(numVal < 1000, Right("000" & CStr(numVal), 3), CStr(numVal))
                NormalizeOptId = "OPT-" & Right("00" & sitePart, 2) & "-" & numFormatted
                Exit Function
            End If
        End If
    End If

    ' Digits only 1-6 chars (e.g. 532 -> OPT-10-532, 1000 -> OPT-10-1000)
    If IsAllDigits(s) And Len(s) >= 1 And Len(s) <= 6 Then
        numVal = CLng(s)
        If numVal >= 1 Then
            numFormatted = IIf(numVal < 1000, Right("000" & CStr(numVal), 3), CStr(numVal))
            NormalizeOptId = "OPT-" & DEFAULT_OPT_SITE & "-" & numFormatted
            Exit Function
        End If
    End If

    NormalizeOptId = ""
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    If s = "" Then Exit Function
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Public Sub UndoLastMasterEntryCommit()
    Dim wsM As Worksheet, wsLst As Worksheet
    Set wsM = ThisWorkbook.Sheets("Master_Entry")
    Set wsLst = ThisWorkbook.Sheets("Validation_Lists")

    Dim lastU As Long
    lastU = wsLst.Cells(wsLst.Rows.Count, "L").End(xlUp).Row
    If lastU < 2 Then
        MsgBox "No previous commit found to undo.", vbInformation, "Nothing to Undo"
        wsM.Activate
        Exit Sub
    End If

    If MsgBox("Undo the last saved commit (" & (lastU - 1) & " field(s)) and move those entries back into Column E?", vbYesNo + vbQuestion, "Confirm Undo Commit") <> vbYes Then
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo UndoErr

    Dim mProt As Boolean
    mProt = wsM.ProtectContents
    If mProt Then wsM.Unprotect Password:=SHEET_PWD

    ' Restore lookup context and clear current uncommitted inputs
    wsM.Range("C3").Value = wsLst.Range("T1").Value
    wsM.Range("C4").Value = wsLst.Range("U1").Value
    wsM.Range("C6").Value = wsLst.Range("O1").Value

    Dim r As Long
    For r = 9 To 67
        If Not wsM.Range("E" & r).Locked Then wsM.Range("E" & r).ClearContents
    Next r
    wsM.Range("F9:F67").ClearContents

    Dim createdP As Long, createdV As Long, createdL As Long, createdC As Long
    createdP = CLng(val(wsLst.Range("P1").Value))
    createdV = CLng(val(wsLst.Range("Q1").Value))
    createdL = CLng(val(wsLst.Range("R1").Value))
    createdC = CLng(val(wsLst.Range("S1").Value))

    Dim touchedLab As Boolean
    touchedLab = (createdL > 0)

    Dim k As Long, undoneCount As Long
    undoneCount = 0

    For k = 2 To lastU
        Dim mRow As Long, shName As String, tRow As Long, tCol As String
        Dim prevVal As Variant, origInput As Variant
        mRow = CLng(wsLst.Cells(k, "L").Value)
        shName = CStr(wsLst.Cells(k, "M").Value)
        tRow = CLng(wsLst.Cells(k, "N").Value)
        tCol = CStr(wsLst.Cells(k, "O").Value)
        prevVal = wsLst.Cells(k, "P").Value
        origInput = wsLst.Cells(k, "Q").Value

        If shName = "Lab_Samples" Then touchedLab = True

        Dim rowWasNew As Boolean
        rowWasNew = ((shName = "Participants" And tRow = createdP) Or _
                     (shName = "Clinical_Visits" And tRow = createdV) Or _
                     (shName = "Lab_Samples" And tRow = createdL) Or _
                     (shName = "CFT_Tracking" And tRow = createdC))

        If Not rowWasNew Then
            Dim wsT As Worksheet
            Set wsT = ThisWorkbook.Sheets(shName)
            If IsEmpty(prevVal) Or CStr(prevVal) = "" Then
                ClearCellSafe wsT, tRow, tCol
            Else
                Dim dmy1 As String, dmy2 As String, isDt As Boolean, isDtTm As Boolean
                GetTargetMapping mRow, dmy1, dmy2, isDt, isDtTm
                WriteCellSafe wsT, tRow, tCol, prevVal, isDt, isDtTm, (shName = "Lab_Samples" And (mRow = 51 Or mRow = 52 Or mRow = 55))
            End If
        End If

        wsM.Range("E" & mRow).Value = origInput
        wsM.Range("F" & mRow).Value = "WARN: Undone - restored to Col E"
        undoneCount = undoneCount + 1
    Next k

    If createdC > 0 Then DeleteRowSafe ThisWorkbook.Sheets("CFT_Tracking"), createdC
    If createdL > 0 Then DeleteRowSafe ThisWorkbook.Sheets("Lab_Samples"), createdL
    If createdV > 0 Then DeleteRowSafe ThisWorkbook.Sheets("Clinical_Visits"), createdV
    If createdP > 0 Then DeleteRowSafe ThisWorkbook.Sheets("Participants"), createdP

    If touchedLab Then SortLabSamplesByDateTime

    wsLst.Range("L1:U70").ClearContents
    Application.Calculate

UndoClean:
    If mProt Then wsM.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
    wsM.Activate
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox undoneCount & " field(s) undone and restored to Column E.", vbInformation, "Undo Complete"
    Exit Sub

UndoErr:
    MsgBox "Undo failed: " & Err.Description, vbCritical, "Undo Error"
    Resume UndoClean
End Sub

Private Sub RecordUndoItem(ByRef arr As Variant, ByVal idx As Long, ByVal mRow As Long, ByVal shName As String, ByVal tRow As Long, ByVal tCol As String, ByVal prevVal As Variant, ByVal rawInput As Variant)
    arr(idx, 1) = mRow
    arr(idx, 2) = shName
    arr(idx, 3) = tRow
    arr(idx, 4) = tCol
    arr(idx, 5) = prevVal
    arr(idx, 6) = rawInput
End Sub

Private Sub DeleteRowSafe(ByVal ws As Worksheet, ByVal rowNum As Long)
    Dim minDataRow As Long
    minDataRow = IIf(ws.Name = "Participants", 3, 2)
    If rowNum < minDataRow Then Exit Sub
    Dim wasProtected As Boolean
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=SHEET_PWD
    ws.Rows(rowNum).Delete
    If wasProtected Then ws.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
End Sub

Private Function IsLockedMasterRow(ByVal r As Long) As Boolean
    Select Case r
        Case 14, 20, 31, 32, 36, 40, 44, 54, 57, 59, 60
            IsLockedMasterRow = True
        Case Else
            IsLockedMasterRow = False
    End Select
End Function

Private Sub GetTargetMapping(ByVal r As Long, ByRef sheetName As String, ByRef colLet As String, ByRef isDateFld As Boolean, ByRef isDateTimeFld As Boolean)
    sheetName = "": colLet = "": isDateFld = False: isDateTimeFld = False
    Select Case r
        ' Demographics & Screening (Participants)
        Case 9:  sheetName = "Participants": colLet = "A"
        Case 10: sheetName = "Participants": colLet = "C"
        Case 11: sheetName = "Participants": colLet = "D"
        Case 12: sheetName = "Participants": colLet = "E"
        Case 13: sheetName = "Participants": colLet = "F":  isDateFld = True
        Case 15: sheetName = "Participants": colLet = "H"
        Case 16: sheetName = "Participants": colLet = "I"
        Case 17: sheetName = "Participants": colLet = "J"
        Case 18: sheetName = "Participants": colLet = "M":  isDateFld = True
        Case 19: sheetName = "Participants": colLet = "P":  isDateFld = True
        Case 21: sheetName = "Participants": colLet = "N"
        Case 22: sheetName = "Participants": colLet = "R"
        Case 23: sheetName = "Participants": colLet = "S"
        Case 24: sheetName = "Participants": colLet = "T"
        Case 25: sheetName = "Participants": colLet = "Z"   ' Reason for Declining / Notes
        Case 26: sheetName = "Participants": colLet = "U"   ' Consent Options
        Case 27: sheetName = "Participants": colLet = "AB"  ' Consents to CFTs (Y/N)
        Case 28: sheetName = "Participants": colLet = "W"
        Case 29: sheetName = "Participants": colLet = "X"
        Case 30: sheetName = "Participants": colLet = "Y"

        ' Clinical Visits
        Case 33: sheetName = "Clinical_Visits": colLet = "E":  isDateFld = True
        Case 34: sheetName = "Clinical_Visits": colLet = "K"   ' Enrolment REDCap
        Case 35: sheetName = "Clinical_Visits": colLet = "L":  isDateFld = True: isDateTimeFld = True
        Case 37: sheetName = "Clinical_Visits": colLet = "R"   ' Visit 1 Midwife
        Case 38: sheetName = "Clinical_Visits": colLet = "S"   ' Visit 1 REDCap
        Case 39: sheetName = "Clinical_Visits": colLet = "T":  isDateFld = True: isDateTimeFld = True
        Case 41: sheetName = "Clinical_Visits": colLet = "AA"  ' Visit 2 Midwife
        Case 42: sheetName = "Clinical_Visits": colLet = "AB"  ' Visit 2 REDCap
        Case 43: sheetName = "Clinical_Visits": colLet = "AC": isDateFld = True: isDateTimeFld = True
        Case 45: sheetName = "Clinical_Visits": colLet = "AI"  ' Visit 3 Midwife
        Case 46: sheetName = "Clinical_Visits": colLet = "AJ"  ' Visit 3 REDCap
        Case 47: sheetName = "Clinical_Visits": colLet = "AK": isDateFld = True
        Case 48: sheetName = "Clinical_Visits": colLet = "AM"
        Case 49: sheetName = "Clinical_Visits": colLet = "AQ"  ' Delivery REDCap

        ' Lab Samples
        Case 50: sheetName = "Lab_Samples": colLet = "E": isDateFld = True
        Case 51: sheetName = "Lab_Samples": colLet = "F"
        Case 52: sheetName = "Lab_Samples": colLet = "G"
        Case 53: sheetName = "Lab_Samples": colLet = "H"
        Case 55: sheetName = "Lab_Samples": colLet = "L"
        Case 56: sheetName = "Lab_Samples": colLet = "M"
        Case 58: sheetName = "Lab_Samples": colLet = "R"

        ' CFT Tracking
        Case 61: sheetName = "CFT_Tracking": colLet = "D": isDateFld = True
        Case 62: sheetName = "CFT_Tracking": colLet = "F"
        Case 63: sheetName = "CFT_Tracking": colLet = "G"

        ' Withdrawal (Participants)
        Case 64: sheetName = "Participants": colLet = "AC": isDateFld = True
        Case 65: sheetName = "Participants": colLet = "AE"
        Case 66: sheetName = "Participants": colLet = "AF"
        Case 67: sheetName = "Participants": colLet = "AG"
    End Select
End Sub

Private Sub WriteCellSafe(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal colLet As String, ByVal val As Variant, ByVal isDateFld As Boolean, ByVal isDateTimeFld As Boolean, Optional ByVal isTimeFld As Boolean = False)
    Dim wasProtected As Boolean
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=SHEET_PWD

    With ws.Range(colLet & rowNum)
        .Value = val
        If isDateTimeFld Then
            .NumberFormat = "dd-mm-yyyy hh:mm;;"
        ElseIf isDateFld Then
            .NumberFormat = "dd-mm-yyyy;;"
        ElseIf isTimeFld Then
            .NumberFormat = "hh:mm"
        End If
    End With

    If wasProtected Then ws.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
End Sub

Public Function NormalizeTimeNoColon(ByVal rawVal As Variant) As Variant
    If IsError(rawVal) Or IsEmpty(rawVal) Then
        NormalizeTimeNoColon = CVErr(xlErrValue)
        Exit Function
    End If

    Dim s As String
    s = Trim(CStr(rawVal))
    If s = "" Then
        NormalizeTimeNoColon = CVErr(xlErrValue)
        Exit Function
    End If

    If VarType(rawVal) = vbDate Or IsNumeric(rawVal) Then
        Dim dVal As Double
        dVal = CDbl(rawVal)
        If dVal >= 0 And dVal < 1 Then
            NormalizeTimeNoColon = dVal
            Exit Function
        End If

        If dVal = Fix(dVal) And dVal >= 0 And dVal <= 2359 Then
            Dim n As Long, hh As Long, mm As Long
            n = CLng(dVal)
            hh = n \ 100
            mm = n Mod 100
            If hh >= 0 And hh <= 23 And mm >= 0 And mm <= 59 Then
                NormalizeTimeNoColon = CDbl(TimeSerial(hh, mm, 0))
                Exit Function
            End If
        End If

        NormalizeTimeNoColon = CVErr(xlErrValue)
        Exit Function
    End If

    If InStr(s, ":") > 0 And InStr(s, "-") = 0 And InStr(s, "/") = 0 Then
        If IsDate(s) Then
            NormalizeTimeNoColon = CDbl(TimeValue(s))
            Exit Function
        End If
    End If

    NormalizeTimeNoColon = CVErr(xlErrValue)
End Function

Public Function ParseDateDDMMYYYY(ByVal v As Variant) As Variant
    If IsError(v) Or IsEmpty(v) Then
        ParseDateDDMMYYYY = CVErr(xlErrValue)
        Exit Function
    End If

    If VarType(v) = vbDate Or IsNumeric(v) Then
        ParseDateDDMMYYYY = CDate(v)
        Exit Function
    End If

    Dim s As String, datePart As String, timePart As String, spPos As Long
    s = Trim(CStr(v))
    spPos = InStr(s, " ")
    If spPos > 0 Then
        datePart = Left(s, spPos - 1)
        timePart = Trim(Mid(s, spPos + 1))
    Else
        datePart = s
        timePart = ""
    End If

    datePart = Replace(Replace(datePart, ".", "/"), "-", "/")
    Dim parts() As String
    parts = Split(datePart, "/")

    Dim d As Long, m As Long, y As Long, parsedDateOk As Boolean
    parsedDateOk = False

    If UBound(parts) = 2 Then
        If IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) Then
            d = CLng(parts(0)): m = CLng(parts(1)): y = CLng(parts(2))
            If y < 100 Then y = 2000 + y
            parsedDateOk = True
        End If
    ElseIf IsAllDigits(datePart) And Len(datePart) = 8 Then
        d = CLng(Left(datePart, 2)): m = CLng(Mid(datePart, 3, 2)): y = CLng(Right(datePart, 4))
        parsedDateOk = True
    End If

    If parsedDateOk Then
        If m >= 1 And m <= 12 And d >= 1 And d <= 31 Then
            Dim dtVal As Date
            dtVal = DateSerial(y, m, d)
            If Day(dtVal) = d And Month(dtVal) = m Then
                If timePart <> "" Then
                    Dim parsedTm As Variant
                    parsedTm = NormalizeTimeNoColon(timePart)
                    If IsError(parsedTm) Then
                        ParseDateDDMMYYYY = CVErr(xlErrValue)
                        Exit Function
                    End If
                    dtVal = dtVal + CDate(parsedTm)
                End If
                ParseDateDDMMYYYY = dtVal
                Exit Function
            End If
        End If
    End If

    If IsDate(v) Then
        ParseDateDDMMYYYY = CDate(v)
    Else
        ParseDateDDMMYYYY = CVErr(xlErrValue)
    End If
End Function

Private Sub ClearCellSafe(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal colLet As String)
    Dim wasProtected As Boolean
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=SHEET_PWD
    ws.Range(colLet & rowNum).ClearContents
    If wasProtected Then ws.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
End Sub

Private Function FindParticipantRow(ByVal ws As Worksheet, ByVal optID As String, ByVal urnVal As String, Optional ByVal lastNameSearch As String = "") As Long
    Dim lastR As Long, r As Long
    lastR = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row
    If ws.Cells(ws.Rows.Count, "A").End(xlUp).Row > lastR Then lastR = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ws.Cells(ws.Rows.Count, "C").End(xlUp).Row > lastR Then lastR = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    If optID <> "" Then
        For r = 3 To lastR
            If UCase(Trim(CStr(ws.Cells(r, "A").Value))) = UCase(optID) Then
                FindParticipantRow = r
                Exit Function
            End If
        Next r
    End If

    If urnVal <> "" And UCase(urnVal) <> "MISSING_CHECK" Then
        For r = 3 To lastR
            If Trim(CStr(ws.Cells(r, "E").Value)) = urnVal Then
                FindParticipantRow = r
                Exit Function
            End If
        Next r
    End If

    If lastNameSearch <> "" Then
        For r = 3 To lastR
            If UCase(Trim(CStr(ws.Cells(r, "C").Value))) = UCase(lastNameSearch) Then
                FindParticipantRow = r
                Exit Function
            End If
        Next r
    End If

    FindParticipantRow = 0
End Function

Private Function CreateNewParticipantRow(ByVal ws As Worksheet, ByVal optID As String, ByVal newURN As String) As Long
    Dim lastR As Long, newR As Long, nextNo As Long
    lastR = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row
    If ws.Cells(ws.Rows.Count, "A").End(xlUp).Row > lastR Then lastR = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If ws.Cells(ws.Rows.Count, "C").End(xlUp).Row > lastR Then lastR = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    If lastR < 2 Then lastR = 2
    newR = lastR + 1
    If lastR >= 3 Then CloneRowFormulas ws, lastR, newR, "A", "AL"

    If lastR >= 3 Then
        nextNo = Application.WorksheetFunction.Max(ws.Range("B3:B" & lastR)) + 1
    Else
        nextNo = 1
    End If
    WriteCellSafe ws, newR, "B", nextNo, False, False
    If optID <> "" Then WriteCellSafe ws, newR, "A", optID, False, False
    If newURN <> "" Then
        If IsNumeric(newURN) Then
            WriteCellSafe ws, newR, "E", CLng(newURN), False, False
        Else
            WriteCellSafe ws, newR, "E", newURN, False, False
        End If
    End If
    CreateNewParticipantRow = newR
End Function

Private Function FindOrCreateVisitRow(ByVal ws As Worksheet, ByVal optID As String, ByRef wasCreated As Boolean) As Long
    wasCreated = False
    Dim lastR As Long, r As Long
    lastR = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastR
        If UCase(Trim(CStr(ws.Cells(r, "A").Value))) = UCase(optID) Then
            FindOrCreateVisitRow = r
            Exit Function
        End If
    Next r

    Dim newR As Long
    newR = lastR + 1
    If lastR >= 2 Then CloneRowFormulas ws, lastR, newR, "A", "AR"
    WriteCellSafe ws, newR, "A", optID, False, False
    wasCreated = True
    FindOrCreateVisitRow = newR
End Function

Private Function FindOrCreateLabRow(ByVal ws As Worksheet, ByVal optID As String, ByVal tpNum As Long, ByRef wasCreated As Boolean) As Long
    wasCreated = False
    Dim lastR As Long, r As Long, keyStr As String
    keyStr = UCase(optID & "_T" & tpNum)
    lastR = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    For r = 2 To lastR
        If UCase(Trim(CStr(ws.Cells(r, "A").Value))) = keyStr Then
            FindOrCreateLabRow = r
            Exit Function
        End If
    Next r

    Dim newR As Long
    newR = lastR + 1
    If lastR >= 2 Then CloneRowFormulas ws, lastR, newR, "A", "V"
    WriteCellSafe ws, newR, "B", optID, False, False
    WriteCellSafe ws, newR, "D", tpNum, False, False
    RebuildLabAutoLocFormulas ws, newR, newR
    wasCreated = True
    FindOrCreateLabRow = newR
End Function

Private Function FindOrCreateCftRow(ByVal ws As Worksheet, ByVal optID As String, ByRef wasCreated As Boolean) As Long
    wasCreated = False
    Dim lastR As Long, r As Long
    lastR = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastR
        If UCase(Trim(CStr(ws.Cells(r, "A").Value))) = UCase(optID) Then
            FindOrCreateCftRow = r
            Exit Function
        End If
    Next r

    Dim newR As Long
    newR = lastR + 1
    If lastR >= 2 Then CloneRowFormulas ws, lastR, newR, "A", "H"
    WriteCellSafe ws, newR, "A", optID, False, False
    wasCreated = True
    FindOrCreateCftRow = newR
End Function

Private Sub CloneRowFormulas(ByVal ws As Worksheet, ByVal srcRow As Long, ByVal dstRow As Long, ByVal startCol As String, ByVal endCol As String)
    Dim wasProtected As Boolean
    wasProtected = ws.ProtectContents
    If wasProtected Then ws.Unprotect Password:=SHEET_PWD

    ws.Range(startCol & srcRow & ":" & endCol & srcRow).Copy Destination:=ws.Range(startCol & dstRow & ":" & endCol & dstRow)
    Dim c As Range
    For Each c In ws.Range(startCol & dstRow & ":" & endCol & dstRow)
        If Not c.HasFormula Then c.ClearContents
    Next c

    If wasProtected Then ws.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
End Sub

Public Sub SyncFormResponsesToLabSamples()
    Dim wsF As Worksheet, wsL As Worksheet, wsLst As Worksheet
    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets("Form_Responses")
    On Error GoTo 0
    If wsF Is Nothing Then
        MsgBox "Sheet 'Form_Responses' was not found.", vbExclamation, "Missing Sheet"
        Exit Sub
    End If

    Set wsL = ThisWorkbook.Sheets("Lab_Samples")
    Set wsLst = ThisWorkbook.Sheets("Validation_Lists")

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo SyncErr

    Dim fProt As Boolean
    fProt = wsF.ProtectContents
    If fProt Then wsF.Unprotect Password:=SHEET_PWD

    Dim lastF As Long, chkCol As Variant, colLast As Long
    lastF = 1
    For Each chkCol In Array("A", "F", "G", "H", "I")
        colLast = wsF.Cells(wsF.Rows.Count, CStr(chkCol)).End(xlUp).Row
        If colLast > lastF Then lastF = colLast
    Next chkCol
    If wsF.ListObjects.Count > 0 Then
        Dim lo As ListObject, tblLast As Long
        Set lo = wsF.ListObjects(1)
        If Not lo.DataBodyRange Is Nothing Then
            tblLast = lo.DataBodyRange.Row + lo.DataBodyRange.Rows.Count - 1
            If tblLast > lastF Then lastF = tblLast
        End If
    End If

    Dim checkStart As Long, r As Long
    checkStart = 2
    If lastF < 2 Then GoTo SyncClean

    checkStart = lastF - 49
    If checkStart < 2 Then checkStart = 2

    If Trim(CStr(wsF.Cells(2, "O").Formula)) <> "" Then
        For r = checkStart To lastF
            If HasFormRowData(wsF, r) Then
                If Trim(CStr(wsF.Cells(r, "O").Formula)) = "" Or Trim(CStr(wsF.Cells(r, "P").Formula)) = "" Or Trim(CStr(wsF.Cells(r, "T").Formula)) = "" Then
                    wsF.Range("O2:T2").Copy Destination:=wsF.Range("O" & r & ":T" & r)
                End If
            End If
        Next r
    End If
    Application.CalculateFull

    For r = checkStart To lastF
        If HasFormRowData(wsF, r) Then
            Dim chkKey As String, chkId As String
            chkKey = SafeCellText(wsF.Cells(r, "P"))
            chkId = SafeCellText(wsF.Cells(r, "A"))
            If chkKey <> "" Then
                If Not IsKeyInLabSamples(wsL, chkKey) Then
                    If UCase(SafeCellText(wsF.Cells(r, "U"))) = "IMPORTED" Then
                        wsF.Cells(r, "U").ClearContents
                    End If
                    If chkId <> "" Then UnlogFormId wsLst, chkId
                End If
            End If
        End If
    Next r

    Dim importedCount As Long, skippedErr As Long, skipDetails As String
    importedCount = 0: skippedErr = 0: skipDetails = ""

    For r = 2 To lastF
        If Not HasFormRowData(wsF, r) Then GoTo NextFormRow

        If Trim(CStr(wsF.Cells(2, "O").Formula)) <> "" Then
            If Trim(CStr(wsF.Cells(r, "O").Formula)) = "" Or Trim(CStr(wsF.Cells(r, "T").Formula)) = "" Then
                wsF.Range("O2:T2").Copy Destination:=wsF.Range("O" & r & ":T" & r)
                wsF.Rows(r).Calculate
            End If
        End If

        Dim qcVal As String, impVal As String, formId As String
        If IsError(wsF.Cells(r, "T").Value) Then
            qcVal = "ERR"
        Else
            qcVal = UCase(SafeCellText(wsF.Cells(r, "T")))
        End If
        impVal = UCase(SafeCellText(wsF.Cells(r, "U")))
        formId = SafeCellText(wsF.Cells(r, "A"))

        If impVal = "IMPORTED" Then GoTo NextFormRow
        If formId <> "" And IsFormIdLogged(wsLst, formId) Then
            wsF.Cells(r, "U").Value = "Imported"
            GoTo NextFormRow
        End If

        If qcVal <> "OK" Then
            skippedErr = skippedErr + 1
            skipDetails = skipDetails & vbCrLf & " - Row " & r & " (ID " & formId & "): Form_QC_Check = " & qcVal
            GoTo NextFormRow
        End If

        Dim optID As String, tpRaw As Variant, tpNum As Long
        optID = UCase(SafeCellText(wsF.Cells(r, "O")))
        tpRaw = wsF.Cells(r, "H").Value
        If optID = "" Or Not IsNumeric(tpRaw) Then
            skippedErr = skippedErr + 1
            skipDetails = skipDetails & vbCrLf & " - Row " & r & " (ID " & formId & "): Missing OPT_ID or Trimester"
            GoTo NextFormRow
        End If
        tpNum = CLng(tpRaw)
        If tpNum < 1 Or tpNum > 3 Then
            skippedErr = skippedErr + 1
            skipDetails = skipDetails & vbCrLf & " - Row " & r & " (ID " & formId & "): Trimester must be 1-3"
            GoTo NextFormRow
        End If

        Dim lRow As Long, wasCreated As Boolean
        lRow = FindOrCreateLabRow(wsL, optID, tpNum, wasCreated)

        Dim parsedDt As Variant
        parsedDt = ParseFormDateSafe(wsF.Cells(r, "F").Value)
        If Not IsEmpty(parsedDt) Then
            WriteCellSafe wsL, lRow, "E", CDate(parsedDt), True, False
        End If

        If Not IsError(wsF.Cells(r, "Q").Value) Then
            If IsNumeric(wsF.Cells(r, "Q").Value) And SafeCellText(wsF.Cells(r, "Q")) <> "" Then
                WriteCellSafe wsL, lRow, "F", CDbl(wsF.Cells(r, "Q").Value), False, False
            End If
        End If
        If Not IsError(wsF.Cells(r, "R").Value) Then
            If IsNumeric(wsF.Cells(r, "R").Value) And SafeCellText(wsF.Cells(r, "R")) <> "" Then
                WriteCellSafe wsL, lRow, "G", CDbl(wsF.Cells(r, "R").Value), False, False
            End If
        End If
        If Not IsError(wsF.Cells(r, "S").Value) Then
            If IsNumeric(wsF.Cells(r, "S").Value) And SafeCellText(wsF.Cells(r, "S")) <> "" Then
                WriteCellSafe wsL, lRow, "L", CDbl(wsF.Cells(r, "S").Value), False, False
            End If
        End If

        If IsNumeric(wsF.Cells(r, "K").Value) And SafeCellText(wsF.Cells(r, "K")) <> "" Then
            WriteCellSafe wsL, lRow, "H", CLng(wsF.Cells(r, "K").Value), False, False
        End If
        If IsNumeric(wsF.Cells(r, "M").Value) And SafeCellText(wsF.Cells(r, "M")) <> "" Then
            WriteCellSafe wsL, lRow, "M", CLng(wsF.Cells(r, "M").Value), False, False
        End If
        If IsNumeric(wsF.Cells(r, "N").Value) And SafeCellText(wsF.Cells(r, "N")) <> "" Then
            WriteCellSafe wsL, lRow, "R", CLng(wsF.Cells(r, "N").Value), False, False
        End If

        wsF.Cells(r, "U").Value = "Imported"
        If formId <> "" Then LogFormId wsLst, formId
        importedCount = importedCount + 1

NextFormRow:
    Next r

    If importedCount > 0 Then SortLabSamplesByDateTime

    Application.Calculate

SyncClean:
    If fProt Then wsF.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    Dim msg As String
    If lastF < 2 Then
        msg = "No form responses found to sync."
    Else
        msg = "Checked last 50 rows (rows " & checkStart & "-" & lastF & ")." & vbCrLf & _
              importedCount & " form response(s) synced to Lab_Samples."
        If skippedErr > 0 Then msg = msg & vbCrLf & skippedErr & " row(s) skipped:" & skipDetails
    End If
    MsgBox msg, vbInformation, "Sync Complete"
    Exit Sub

SyncErr:
    MsgBox "Sync failed on Form_Responses row " & r & ": " & Err.Description, vbCritical, "Sync Error"
    Resume SyncClean
End Sub

Private Function HasFormRowData(ByVal wsF As Worksheet, ByVal r As Long) As Boolean
    HasFormRowData = (SafeCellText(wsF.Cells(r, "F")) <> "" Or _
                      SafeCellText(wsF.Cells(r, "G")) <> "" Or _
                      SafeCellText(wsF.Cells(r, "H")) <> "" Or _
                      SafeCellText(wsF.Cells(r, "I")) <> "")
End Function

Private Function SafeCellText(ByVal c As Range) As String
    If IsError(c.Value) Or IsEmpty(c.Value) Then
        SafeCellText = ""
    Else
        SafeCellText = Trim(CStr(c.Value))
    End If
End Function

Private Function IsKeyInLabSamples(ByVal wsL As Worksheet, ByVal visitKey As String) As Boolean
    Dim lastL As Long, i As Long
    lastL = wsL.Cells(wsL.Rows.Count, "A").End(xlUp).Row
    If wsL.Cells(wsL.Rows.Count, "B").End(xlUp).Row > lastL Then lastL = wsL.Cells(wsL.Rows.Count, "B").End(xlUp).Row
    For i = 2 To lastL
        If Not IsError(wsL.Cells(i, "A").Value) Then
            If UCase(Trim(CStr(wsL.Cells(i, "A").Value))) = UCase(visitKey) Then
                IsKeyInLabSamples = True
                Exit Function
            End If
        End If
    Next i
    IsKeyInLabSamples = False
End Function

Private Function ParseFormDateSafe(ByVal v As Variant) As Variant
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        ParseFormDateSafe = CDate(v)
        Exit Function
    End If
    If IsNumeric(v) Then
        If val(v) > 20000 And val(v) < 80000 Then
            ParseFormDateSafe = CDate(val(v))
            Exit Function
        End If
    End If
    Dim s As String
    s = Trim(CStr(v))
    If Len(s) >= 10 And Mid(s, 5, 1) = "-" And Mid(s, 8, 1) = "-" Then
        If IsNumeric(Left(s, 4)) And IsNumeric(Mid(s, 6, 2)) And IsNumeric(Mid(s, 9, 2)) Then
            ParseFormDateSafe = DateSerial(CLng(Left(s, 4)), CLng(Mid(s, 6, 2)), CLng(Mid(s, 9, 2)))
            Exit Function
        End If
    End If
End Function

Private Function IsFormIdLogged(ByVal wsLst As Worksheet, ByVal formId As String) As Boolean
    Dim lastW As Long, i As Long
    lastW = wsLst.Cells(wsLst.Rows.Count, "W").End(xlUp).Row
    For i = 2 To lastW
        If Trim(CStr(wsLst.Cells(i, "W").Value)) = formId Then
            IsFormIdLogged = True
            Exit Function
        End If
    Next i
    IsFormIdLogged = False
End Function

Private Sub LogFormId(ByVal wsLst As Worksheet, ByVal formId As String)
    Dim lastW As Long
    lastW = wsLst.Cells(wsLst.Rows.Count, "W").End(xlUp).Row
    If lastW < 1 Then lastW = 1
    If wsLst.Range("W1").Value = "" Then wsLst.Range("W1").Value = "Imported_Form_IDs"
    wsLst.Cells(lastW + 1, "W").Value = formId
End Sub

Private Sub UnlogFormId(ByVal wsLst As Worksheet, ByVal formId As String)
    If formId = "" Then Exit Sub
    Dim lastW As Long, i As Long
    lastW = wsLst.Cells(wsLst.Rows.Count, "W").End(xlUp).Row
    For i = lastW To 2 Step -1
        If Trim(CStr(wsLst.Cells(i, "W").Value)) = formId Then
            wsLst.Cells(i, "W").ClearContents
        End If
    Next i
End Sub

Public Sub SortLabSamplesByDateTime()
    Dim wsL As Worksheet
    Set wsL = ThisWorkbook.Sheets("Lab_Samples")

    Dim lastR As Long, colLet As Variant, cLast As Long
    lastR = 1
    For Each colLet In Array("B", "E", "F", "J", "O", "S")
        cLast = wsL.Cells(wsL.Rows.Count, CStr(colLet)).End(xlUp).Row
        If cLast > lastR Then lastR = cLast
    Next colLet
    If lastR < 2 Then Exit Sub

    ' Find the last row that has any manual cryobox location override (Cols J, O, or S)
    Dim lastManualRow As Long, r As Long
    lastManualRow = 1
    For r = lastR To 2 Step -1
        If Trim(CStr(wsL.Cells(r, "J").Value)) <> "" Or _
           Trim(CStr(wsL.Cells(r, "O").Value)) <> "" Or _
           Trim(CStr(wsL.Cells(r, "S").Value)) <> "" Then
            lastManualRow = r
            Exit For
        End If
    Next r

    Dim startSortRow As Long
    startSortRow = lastManualRow + 1
    If startSortRow > lastR Then Exit Sub

    Dim wasProt As Boolean, prevEvents As Boolean, prevScreen As Boolean
    wasProt = wsL.ProtectContents
    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo SortClean

    If wasProt Then wsL.Unprotect Password:=SHEET_PWD
    If wsL.FilterMode Then wsL.ShowAllData

    If startSortRow < lastR Then
        With wsL.Sort
            .SortFields.Clear
            .SortFields.Add Key:=wsL.Range("E" & startSortRow & ":E" & lastR), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add Key:=wsL.Range("F" & startSortRow & ":F" & lastR), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add Key:=wsL.Range("B" & startSortRow & ":B" & lastR), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add Key:=wsL.Range("D" & startSortRow & ":D" & lastR), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange wsL.Range("A" & startSortRow & ":V" & lastR)
            .Header = xlNo
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply
        End With
    End If

    RebuildLabAutoLocFormulas wsL, startSortRow, lastR
    Application.Calculate

SortClean:
    If wasProt Then wsL.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
End Sub

Private Sub RebuildLabAutoLocFormulas(ByVal wsL As Worksheet, ByVal fromRow As Long, ByVal toRow As Long)
    Dim wasProt As Boolean
    wasProt = wsL.ProtectContents
    If wasProt Then wsL.Unprotect Password:=SHEET_PWD

    Dim r As Long
    Dim pPrev As String, sPrev As String, rPrev As String
    Dim pStart As String, pEnd As String, sStart As String, sEnd As String, rStart As String, rEnd As String

    For r = fromRow To toRow
        If r <= 2 Then
            pPrev = "0"
            sPrev = "0"
            rPrev = "0"
        Else
            pPrev = "IFERROR(LOOKUP(2,1/(Cryobox_Live_Calc!$E$2:E" & (r - 1) & ">0),Cryobox_Live_Calc!$E$2:E" & (r - 1) & "),0)"
            sPrev = "IFERROR(LOOKUP(2,1/(Cryobox_Live_Calc!$I$2:I" & (r - 1) & ">0),Cryobox_Live_Calc!$I$2:I" & (r - 1) & "),0)"
            rPrev = "IFERROR(LOOKUP(2,1/(Cryobox_Live_Calc!$N$2:N" & (r - 1) & ">0),Cryobox_Live_Calc!$N$2:N" & (r - 1) & "),0)"
        End If

        pStart = """P.""&TEXT(INT((" & pPrev & ")/100)+1,""000"")&"".""&CHAR(65+INT(MOD(" & pPrev & ",100)/10))&(MOD(" & pPrev & ",10)+1)"
        pEnd = """P.""&TEXT(INT((" & pPrev & "+H" & r & "-1)/100)+1,""000"")&"".""&CHAR(65+INT(MOD(" & pPrev & "+H" & r & "-1,100)/10))&(MOD(" & pPrev & "+H" & r & "-1,10)+1)"
        wsL.Range("K" & r).Formula = "=IF(OR(H" & r & "="""", H" & r & "<=0), """", IF(H" & r & "=1, " & pStart & ", " & pStart & "&"" - ""&" & pEnd & "))"

        sStart = """S.""&TEXT(INT((" & sPrev & ")/100)+1,""000"")&"".""&CHAR(65+INT(MOD(" & sPrev & ",100)/10))&(MOD(" & sPrev & ",10)+1)"
        sEnd = """S.""&TEXT(INT((" & sPrev & "+M" & r & "-1)/100)+1,""000"")&"".""&CHAR(65+INT(MOD(" & sPrev & "+M" & r & "-1,100)/10))&(MOD(" & sPrev & "+M" & r & "-1,10)+1)"
        wsL.Range("P" & r).Formula = "=IF(OR(M" & r & "="""", M" & r & "<=0), """", IF(M" & r & "=1, " & sStart & ", " & sStart & "&"" - ""&" & sEnd & "))"

        rStart = """R.""&TEXT(INT((" & rPrev & ")/49)+1,""000"")&"".""&CHAR(65+INT(MOD(" & rPrev & ",49)/7))&(MOD(MOD(" & rPrev & ",49),7)+1)"
        rEnd = """R.""&TEXT(INT((" & rPrev & "+R" & r & "-1)/49)+1,""000"")&"".""&CHAR(65+INT(MOD(" & rPrev & "+R" & r & "-1,49)/7))&(MOD(MOD(" & rPrev & "+R" & r & "-1,49),7)+1)"
        wsL.Range("T" & r).Formula = "=IF(OR(R" & r & "="""", R" & r & "<=0), """", IF(R" & r & "=1, " & rStart & ", " & rStart & "&"" - ""&" & rEnd & "))"
    Next r

    If wasProt Then wsL.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
End Sub

Private Function FindLabRowByOptTp(ByVal wsL As Worksheet, ByVal optID As String, ByVal tpNum As Long) As Long
    Dim lastR As Long, r As Long
    lastR = wsL.Cells(wsL.Rows.Count, "B").End(xlUp).Row
    For r = 2 To lastR
        If UCase(Trim(CStr(wsL.Cells(r, "B").Value))) = UCase(Trim(optID)) And CLng(val(wsL.Cells(r, "D").Value)) = tpNum Then
            FindLabRowByOptTp = r
            Exit Function
        End If
    Next r
End Function
```
""")
# ==============================================================================
# CONFIGURATION & STYLES
# ==============================================================================
OUTPUT_FILE = "OPTIMA_Master_Database.xlsx"

CLR_PART = "2F5597"   # Navy Blue -> Participants
CLR_VIS  = "2E7D32"   # Forest Green -> Clinical_Visits
CLR_LAB  = "6A1B9A"   # Deep Purple -> Lab_Samples
CLR_CFT  = "C55A11"   # Burnt Orange -> CFT_Tracking
CLR_MAP  = "00838F"   # Teal -> Cryobox_Visual_Map
CLR_AUD  = "C00000"   # Crimson -> Data_Quality_Audit
CLR_DASH = "1F4E78"   # Dark Slate Blue -> Dashboard
CLR_MST  = "44546A"   # Dark Steel -> Master_Entry

TINT_PART = PatternFill("solid", fgColor="EDF2F8")
TINT_VIS  = PatternFill("solid", fgColor="EDF7ED")
TINT_LAB  = PatternFill("solid", fgColor="F5EEF8")
TINT_CFT  = PatternFill("solid", fgColor="FDF2E9")

SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
FORMULA_FILL   = PatternFill("solid", fgColor="EAF2F8")
INPUT_FILL     = PatternFill("solid", fgColor="FFFFFF")
MUTED_FILL     = PatternFill("solid", fgColor="EDEDED")
YELLOW_FILL    = PatternFill("solid", fgColor="FFEB9C")


def cf_fill(hex_color):
    """Conditional formatting <dxf> in Excel desktop requires both fgColor and bgColor."""
    return PatternFill(patternType="solid", fgColor=hex_color, bgColor=hex_color)


HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BOLD_FONT   = Font(name="Calibri", size=11, bold=True)
REG_FONT    = Font(name="Calibri", size=11)
LINK_FONT   = Font(name="Calibri", size=10, bold=True, underline="single", color="FFFFFF")

RED_FILL_CF    = cf_fill("FFC7CE")
RED_FONT       = Font(name="Calibri", size=11, color="9C0006", bold=True)
WARN_FILL_CF   = cf_fill("F4B084")
WARN_FONT      = Font(name="Calibri", size=11, color="833C0C", bold=True)
YELLOW_FILL_CF = cf_fill("FFEB9C")
YELLOW_FONT    = Font(name="Calibri", size=11, color="9C6500", bold=True)
GREEN_FILL_CF  = cf_fill("C6EFCE")
GREEN_FONT     = Font(name="Calibri", size=11, color="006100", bold=True)

ROW_ERR_FILL   = cf_fill("FFE6E6")
ROW_WARN_FILL  = cf_fill("FFF2CC")
AUDIT_ACT_FILL = cf_fill("FFC7CE")
AUDIT_OK_FILL  = cf_fill("C6EFCE")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
INPUT_BORDER = Border(
    left=Side(style="medium", color="2F5597"),
    right=Side(style="medium", color="2F5597"),
    top=Side(style="thin", color="2F5597"),
    bottom=Side(style="thin", color="2F5597"),
)

CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
UNLOCKED = Protection(locked=False)


# ==============================================================================
# HELPERS
# ==============================================================================
def rng(sheet_name, col_let, r1, r2):
    return f"{sheet_name}!${col_let}${r1}:${col_let}${r2}"


def normalise_opt_id(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        num = int(val)
        return f"OPT-10-{num:03d}" if num > 0 else None
    s = str(val).strip()
    if not s or s.upper() in {"OPT", "STUDY ID", "PARTICIPANT"} or s.startswith("#"):
        return None
    m = re.search(r"(\d+)\s*$", s)
    return f"OPT-10-{int(m.group(1)):03d}" if m else None


def normalise_urn(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).strip()
    if not s:
        return None
    if s.startswith("#"):
        return "MISSING_CHECK"
    return int(s) if s.isdigit() else s


def to_date(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or s.lower() in {"no", "yes", "???", "unknown", "na", "n/a"} or s.startswith("#"):
        return None
    s_norm = re.sub(r"[.\-]", "/", s)
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y/%m/%d"):
        try:
            d = datetime.strptime(s_norm, fmt).date()
            if d.year < 1920 and not fmt.endswith("%y"):
                return None
            return d
        except ValueError:
            pass
    return None


def to_datetime_keep_time(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, datetime):
        return val.date() if (val.hour == 0 and val.minute == 0 and val.second == 0) else val
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or s.startswith("#"):
        return None
    s_norm = re.sub(r"[.\-]", "/", s)
    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%y %H:%M", "%d/%m/%Y %I:%M %p", "%d/%m/%Y", "%d/%m/%y", "%Y/%m/%d"):
        try:
            dt = datetime.strptime(s_norm, fmt)
            return dt.date() if (dt.hour == 0 and dt.minute == 0) else dt
        except ValueError:
            pass
    return None


def to_time_val(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, dt_time):
        return val
    if isinstance(val, datetime):
        return val.time()
    s = str(val).strip()
    if not s or s.startswith("#"):
        return None
    s_norm = s.replace(".", ":")
    for fmt in ("%H:%M", "%H:%M:%S", "%I:%M %p", "%I:%M%p"):
        try:
            return datetime.strptime(s_norm, fmt).time()
        except ValueError:
            pass
    return None


def swap_day_month(d):
    if d is None or d.day == d.month or d.day > 12:
        return None
    try:
        return date(d.year, d.day, d.month)
    except ValueError:
        return None


def gest_wd_to_days(val):
    if val is None or isinstance(val, (date, datetime)):
        return None
    s = str(val).strip()
    if not s or s.startswith("#"):
        return None
    try:
        if "." in s:
            w_s, d_s = s.split(".", 1)
            w, d = int(w_s), (int(d_s[0]) if d_s else 0)
        else:
            w, d = int(float(s)), 0
        if 0 <= d <= 6 and 0 <= w <= 45:
            return w * 7 + d
    except ValueError:
        pass
    return None


def calc_gest_days(edc, ref_date):
    return None if (edc is None or ref_date is None) else 280 - (edc - ref_date).days


def excel_1900_date_to_age(val):
    if isinstance(val, datetime):
        val = val.date()
    if isinstance(val, date) and val.year == 1900:
        return (val - date(1899, 12, 31)).days
    if isinstance(val, (int, float)) and 10 <= val <= 70:
        return int(val)
    if isinstance(val, str) and val.strip().isdigit():
        num = int(val.strip())
        if 10 <= num <= 70:
            return num
    return None


def generate_date_candidates(raw_val, allow_year_fix=False, expected_year=2026):
    d = to_date(raw_val)
    if d is None:
        return []
    cands = [(d, None)]
    sw = swap_day_month(d)
    if sw:
        cands.append((sw, "Swapped DD/MM <-> MM/DD"))
    if allow_year_fix:
        for base_d, reason in list(cands):
            for yr in {base_d.year - 1, base_d.year + 1, expected_year, expected_year + 1}:
                if yr != base_d.year and 2024 <= yr <= 2028:
                    try:
                        cand_y = date(yr, base_d.month, base_d.day)
                        tag = f"Year fix ({base_d.year}->{yr})"
                        cands.append((cand_y, f"{reason} + {tag}" if reason else tag))
                    except ValueError:
                        pass
    return cands


def clean_text(val, col_type=None):
    if val is None:
        return None
    if not isinstance(val, str):
        return val
    s = val.strip()
    if not s:
        return None
    if col_type == "note" and s.lower() == "f":
        return None
    if col_type == "cardiac" and s == "Mo":
        return "No"
    if col_type == "midwife" and s == "Jenny":
        return "Jen"
    replacements = {
        "wab=nting": "wanting",
        "Concented": "Consented",
        "conent": "consent",
        "availeble": "available",
        "committments": "commitments",
    }
    for bad, good in replacements.items():
        s = s.replace(bad, good)
    return s


def style_header_row(ws, row_idx, num_cols, hex_color):
    fill = PatternFill("solid", fgColor=hex_color)
    ws.row_dimensions[row_idx].height = 30
    for c in range(1, num_cols + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = fill
        cell.font = HEADER_FONT
        cell.alignment = CENTER_ALIGN


def add_status_cf(ws, cell_range, top_left_cell):
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'OR({top_left_cell}="OK",ISNUMBER(SEARCH("OK -", {top_left_cell})))'], fill=GREEN_FILL_CF, font=GREEN_FONT),
    )
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'ISNUMBER(SEARCH("ERR", {top_left_cell}))'], fill=RED_FILL_CF, font=RED_FONT),
    )
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'OR(ISNUMBER(SEARCH("WARN", {top_left_cell})), ISNUMBER(SEARCH("Check", {top_left_cell})))'], fill=WARN_FILL_CF, font=WARN_FONT),
    )
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'OR(ISNUMBER(SEARCH("TODO", {top_left_cell})), ISNUMBER(SEARCH("Unmatched", {top_left_cell})), ISNUMBER(SEARCH("Pending", {top_left_cell})))'], fill=YELLOW_FILL_CF, font=YELLOW_FONT),
    )


def add_row_alert_cf(ws, end_col, end_row, err_formula=None, warn_formula=None, start_row=2):
    rng_str = f"A{start_row}:{end_col}{end_row}"
    if err_formula:
        ws.conditional_formatting.add(rng_str, FormulaRule(formula=[err_formula], fill=ROW_ERR_FILL))
    if warn_formula:
        ws.conditional_formatting.add(rng_str, FormulaRule(formula=[warn_formula], fill=ROW_WARN_FILL))


def protect_ws(ws):
    ws.protection.sheet = True
    ws.protection.set_password("optima")
    ws.protection.autoFilter = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False


def apply_sheet_protection(ws, editable_cols, start_row, end_row, date_cols=(), time_cols=(), dec_cols=(), int_cols=()):
    for r in range(start_row, end_row + 1):
        for c_let in editable_cols:
            cell = ws[f"{c_let}{r}"]
            cell.protection = UNLOCKED
            if cell.fill == PatternFill():
                cell.fill = INPUT_FILL
        for c_let in date_cols:
            ws[f"{c_let}{r}"].number_format = "dd-mm-yyyy;;"
        for c_let in time_cols:
            ws[f"{c_let}{r}"].number_format = "hh:mm;;"
        for c_let in dec_cols:
            ws[f"{c_let}{r}"].number_format = "0.0"
        for c_let in int_cols:
            ws[f"{c_let}{r}"].number_format = "0"

    protect_ws(ws)


def expand_box_range(loc_str):
    if not isinstance(loc_str, str) or not loc_str.strip():
        return []
    s = loc_str.strip().upper()
    parts = [p.strip() for p in re.split(r"\s*-\s*", s) if p.strip()]
    m1 = re.match(r"^([PSR])\.?(\d{1,3})\.?([A-J])(\d{1,2})$", parts[0])
    if not m1:
        return []
    prefix, box_num, r1_let, c1_str = m1.groups()
    box_id = f"{prefix}.{box_num.zfill(3)}"
    r1_idx, c1_num = ord(r1_let) - 65, int(c1_str)
    if len(parts) == 1:
        return [(box_id, r1_let, c1_num)]
    m2 = re.match(r"^(?:([PSR])\.?(\d{1,3})\.?)?([A-J])(\d{1,2})$", parts[1])
    if not m2:
        return [(box_id, r1_let, c1_num)]
    _, b2, r2_let, c2_str = m2.groups()
    r2_idx, c2_num = ord(r2_let) - 65, int(c2_str)
    b1_n = int(box_num)
    b2_n = int(b2) if b2 else b1_n
    g1 = (b1_n - 1) * 100 + r1_idx * 10 + (c1_num - 1)
    g2 = (b2_n - 1) * 100 + r2_idx * 10 + (c2_num - 1)
    if g2 < g1 or (g2 - g1) > 25:
        return [(box_id, r1_let, c1_num)]
    res = []
    for g in range(g1, g2 + 1):
        bx = f"{prefix}.{(g // 100) + 1:03d}"
        rem = g % 100
        res.append((bx, chr(65 + (rem // 10)), (rem % 10) + 1))
    return res


def normalise_box_loc(loc_str):
    coords = expand_box_range(loc_str)
    if not coords:
        return loc_str
    start_s = f"{coords[0][0]}.{coords[0][1]}{coords[0][2]}"
    if len(coords) == 1:
        return start_s
    end_s = f"{coords[-1][0]}.{coords[-1][1]}{coords[-1][2]}"
    return f"{start_s} - {end_s}"


# ==============================================================================
# MAIN BUILDER (CACHED IN-MEMORY FOR STREAMLIT)
# ==============================================================================
@st.cache_data(show_spinner=False)
def build_new_workbook(file_bytes: bytes):
    wb_in = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    audit_log = []

    # --------------------------------------------------------------------------
    # STEP 1: READ ACTIVITY TRACKING
    # --------------------------------------------------------------------------
    ws_act_in = wb_in["Activity tracking"] if "Activity tracking" in wb_in.sheetnames else None
    urn_to_opt, act_rows, act_extra_by_opt = {}, [], {}

    if ws_act_in:
        for r in range(8, ws_act_in.max_row + 1):
            opt_id = normalise_opt_id(ws_act_in[f"B{r}"].value)
            urn = normalise_urn(ws_act_in[f"E{r}"].value)
            if not opt_id and not urn:
                continue
            if urn and urn != "MISSING_CHECK" and opt_id:
                urn_to_opt[urn] = opt_id
            act_extra_by_opt[opt_id] = {
                "last_name": clean_text(ws_act_in[f"C{r}"].value),
                "first_name": clean_text(ws_act_in[f"D{r}"].value),
                "urn": urn,
                "dob": to_date(ws_act_in[f"F{r}"].value),
                "edc": to_date(ws_act_in[f"G{r}"].value),
                "atsi": clean_text(ws_act_in[f"M{r}"].value),
                "future_studies": clean_text(ws_act_in[f"N{r}"].value),
                "consent_options": clean_text(ws_act_in[f"O{r}"].value),
            }
            act_rows.append({
                "opt_id": opt_id,
                "enrol_appt": to_datetime_keep_time(ws_act_in[f"H{r}"].value),
                "cfts_loc": clean_text(ws_act_in[f"L{r}"].value),
                "uss": clean_text(ws_act_in[f"Q{r}"].value),
                "enrol_iemr": clean_text(ws_act_in[f"P{r}"].value),
                "enrol_mw": clean_text(ws_act_in[f"R{r}"].value, "midwife"),
                "enrol_redcap": clean_text(ws_act_in[f"S{r}"].value),
                "v1_dt": to_datetime_keep_time(ws_act_in[f"T{r}"].value),
                "v1_iemr": clean_text(ws_act_in[f"Y{r}"].value),
                "v1_mw": clean_text(ws_act_in[f"Z{r}"].value, "midwife"),
                "v1_redcap": clean_text(ws_act_in[f"AA{r}"].value),
                "v2_dt": to_datetime_keep_time(ws_act_in[f"AB{r}"].value),
                "v2_bp": clean_text(ws_act_in[f"AD{r}"].value),
                "v2_iemr": clean_text(ws_act_in[f"AH{r}"].value),
                "v2_mw": clean_text(ws_act_in[f"AI{r}"].value, "midwife"),
                "v2_redcap": clean_text(ws_act_in[f"AJ{r}"].value),
                "v3_dt": to_datetime_keep_time(ws_act_in[f"AK{r}"].value),
                "v3_iemr": clean_text(ws_act_in[f"AP{r}"].value),
                "v3_mw": clean_text(ws_act_in[f"AQ{r}"].value, "midwife"),
                "v3_redcap": clean_text(ws_act_in[f"AR{r}"].value),
                "del_dt": to_datetime_keep_time(ws_act_in[f"AS{r}"].value),
                "del_mode": clean_text(ws_act_in[f"AU{r}"].value),
                "plac_comp": clean_text(ws_act_in[f"AV{r}"].value),
                "del_iemr": clean_text(ws_act_in[f"AW{r}"].value),
                "del_mw": clean_text(ws_act_in[f"AX{r}"].value, "midwife"),
                "del_redcap": clean_text(ws_act_in[f"AY{r}"].value),
            })

    # --------------------------------------------------------------------------
    # STEP 2: CREATE SHEETS + TAB COLORS
    # --------------------------------------------------------------------------
    ws_master = wb_out.create_sheet("Master_Entry")
    ws_dash   = wb_out.create_sheet("Dashboard")
    ws_part   = wb_out.create_sheet("Participants")
    ws_vis    = wb_out.create_sheet("Clinical_Visits")
    ws_lab    = wb_out.create_sheet("Lab_Samples")
    ws_cft    = wb_out.create_sheet("CFT_Tracking")
    ws_map    = wb_out.create_sheet("Cryobox_Visual_Map")
    ws_aud    = wb_out.create_sheet("Data_Quality_Audit")
    ws_lists  = wb_out.create_sheet("Validation_Lists")
    ws_live   = wb_out.create_sheet("Cryobox_Live_Calc")

    ws_master.sheet_properties.tabColor = CLR_MST
    ws_dash.sheet_properties.tabColor   = CLR_DASH
    ws_part.sheet_properties.tabColor   = CLR_PART
    ws_vis.sheet_properties.tabColor    = CLR_VIS
    ws_lab.sheet_properties.tabColor    = CLR_LAB
    ws_cft.sheet_properties.tabColor    = CLR_CFT
    ws_map.sheet_properties.tabColor    = CLR_MAP
    ws_aud.sheet_properties.tabColor    = CLR_AUD

    # Pre-compute reference bounds so audit formulas match exact ranges
    ws_scr_in = wb_in["Screening log"] if "Screening log" in wb_in.sheetnames else wb_in.active
    scr_max = ws_scr_in.max_row
    while scr_max >= 8 and all(ws_scr_in.cell(scr_max, c).value is None for c in range(1, 30)):
        scr_max -= 1
    p_end_ref = max((scr_max - 7) + len(act_extra_by_opt) + 200, 1000)

    ws_smp_in = wb_in["Sample tracking"] if "Sample tracking" in wb_in.sheetnames else None
    l_est = (ws_smp_in.max_row - 8) if ws_smp_in else 10
    l_end_ref = max(l_est + 300, 2000)

    # --------------------------------------------------------------------------
    # STEP 3: PARTICIPANTS (Cols A..AL)
    # --------------------------------------------------------------------------
    part_headers = [
        "OPT_ID", "Legacy_Screening_No", "Last_Name", "First_Name", "URN", "DOB", "Age",
        "English_Speaking", "Maternal_Cardiac_Disease", "Singleton", "Major_Fetal_Anomaly",
        "ATSI_Status", "EDC", "FIN_Notes", "FIN_Number", "Screening_Date", "Screen_Gest_WD",
        "PI_Given", "Phone_Call_Consent", "Consent_Form_Signed", "Consent_Options",
        "Future_Studies_Consent", "Referral_Made", "Document_in_ieMR", "Screening_Midwife",
        "Declined_or_Admin_Notes", "Date_of_CFTs_at_QH", "Consents_to_CFTs",
        "Withdrawal_Date", "Withdrawal_Gest_WD", "Withdrawal_Reason",
        "Withdrawal_Signed_Scanned", "Withdrawal_Midwife",
        "Enrolment_Status", "Enrol_Timing", "FIN_Clinical_Flags", "CFT_Retrieved_Status", "Validation_Flag",
    ]
    ws_part["A1"] = "Filter View:"
    ws_part["A1"].font = HEADER_FONT
    ws_part["A1"].fill = PatternFill("solid", fgColor=CLR_PART)
    ws_part["B1"] = "All"
    ws_part["B1"].font = BOLD_FONT
    ws_part["B1"].fill = YELLOW_FILL
    ws_part["B1"].border = INPUT_BORDER
    ws_part["B1"].protection = UNLOCKED
    ws_part["C1"] = "Showing:"
    ws_part["C1"].font = BOLD_FONT
    ws_part["C1"].fill = SUBHEADER_FILL
    ws_part["D1"] = f'=SUBTOTAL(103, E3:E{p_end_ref}) & " shown"'
    ws_part["D1"].font = BOLD_FONT
    ws_part["D1"].fill = FORMULA_FILL
    ws_part.merge_cells("E1:AL1")
    ws_part["E1"] = "Use B1 dropdown to filter: All, Enrolled (Has OPT ID), Unenrolled (No OPT ID), Consented (Signed/Verbal), or Consented (Pending Enrol)."
    ws_part["E1"].font = Font(name="Calibri", size=10, italic=True, color="595959")
    ws_part.row_dimensions[1].height = 24

    for c_i, h in enumerate(part_headers, start=1):
        ws_part.cell(2, c_i, h)
    style_header_row(ws_part, 2, len(part_headers), CLR_PART)

    raw_scr_dates = [
        d if (d := to_date(ws_scr_in[f"P{r}"].value)) and 2025 <= d.year <= 2027 else None
        for r in range(8, scr_max + 1)
    ]

    def neighbor_median(idx):
        win = [raw_scr_dates[j].toordinal() for j in range(max(0, idx - 6), min(len(raw_scr_dates), idx + 7)) if raw_scr_dates[j]]
        return date.fromordinal(int(statistics.median(win))) if win else date(2026, 6, 1)

    matched_opts_in_participants, seen_urns, seen_scr_nos = set(), {}, {}
    all_opt_ids = set()
    out_r = 3

    def build_age_fml(row_i, legacy_age):
        fb = str(legacy_age) if legacy_age is not None else '""'
        end_d = f'IF(ISNUMBER(P{row_i}), P{row_i}, TODAY())'
        txt_d = f'DATE(MID(F{row_i},7,4), MID(F{row_i},4,2), LEFT(F{row_i},2))'
        return (
            f'=IF(ISNUMBER(F{row_i}), IF(F{row_i}>{end_d}, "ERR: DOB > Screen", IFERROR(DATEDIF(F{row_i}, {end_d}, "Y"), "ERR: DOB")), '
            f'IF(F{row_i}<>"", IFERROR(IF({txt_d}>{end_d}, "ERR: DOB > Screen", DATEDIF({txt_d}, {end_d}, "Y")), "ERR: Bad DOB"), {fb}))'
        )

    for idx, r in enumerate(range(8, scr_max + 1)):
        row_no = ws_scr_in[f"B{r}"].value
        lname = clean_text(ws_scr_in[f"C{r}"].value)
        fname = clean_text(ws_scr_in[f"D{r}"].value)
        raw_urn = ws_scr_in[f"E{r}"].value
        urn = normalise_urn(raw_urn)
        if row_no is None and urn is None and lname is None:
            continue

        is_dummy = (str(lname or "").lower() == "smith" and str(urn) == "123456")
        if raw_urn is not None and str(raw_urn).startswith("#"):
            audit_log.append((
                "Participants", out_r, row_no, str(raw_urn), "E", str(raw_urn), "#VALUE! in URN", "Set to MISSING_CHECK",
                f'=IF(AND(Participants!E{out_r}<>"",Participants!E{out_r}<>"MISSING_CHECK"),"SOLVED","ACTION NEEDED")',
                f"1. Look up Screening_No {row_no} in ieMR. 2. Open Participants row {out_r} Col E (or Master_Entry). 3. Replace MISSING_CHECK with the real URN.",
            ))

        opt_id = urn_to_opt.get(urn)
        if opt_id:
            matched_opts_in_participants.add(opt_id)
            all_opt_ids.add(opt_id)
        extra = act_extra_by_opt.get(opt_id, {})

        lname = lname or extra.get("last_name")
        fname = fname or extra.get("first_name")
        dob_dt = to_date(ws_scr_in[f"F{r}"].value) or extra.get("dob")

        if row_no is not None and not is_dummy:
            rk = str(row_no).strip()
            if rk in seen_scr_nos:
                audit_log.append((
                    "Participants", out_r, rk, urn, "B", rk, f"Duplicate Screening_No (row {seen_scr_nos[rk]})", "Kept for review",
                    "SOLVED (Auto)",
                    "No action needed. OPT_ID and URN are primary keys; legacy number kept for traceability.",
                ))
            else:
                seen_scr_nos[rk] = out_r

        if urn and urn != "MISSING_CHECK":
            if urn in seen_urns:
                aud_r_idx = len(audit_log) + 2
                audit_log.append((
                    "Participants", out_r, row_no, urn, "E", urn, f"Duplicate URN (row {seen_urns[urn]})", "Highlighted WARN",
                    f'=IF(COUNTIF(Participants!$E$3:$E${p_end_ref},D{aud_r_idx})<=1,"SOLVED",IF(OR(Participants!AH{out_r}="Declined / Lost",Participants!AH{out_r}="Withdrawn",Participants!AH{out_r}="Ineligible"),"SOLVED","ACTION NEEDED"))',
                    f"1. Compare Participants row {seen_urns[urn]} and row {out_r} for URN {urn}. 2. Ensure the inactive duplicate is marked Declined/Ineligible or remove duplicate.",
                ))
            else:
                seen_urns[urn] = out_r

        raw_age = ws_scr_in[f"G{r}"].value
        age_int = excel_1900_date_to_age(raw_age)
        if isinstance(raw_age, (date, datetime)) and raw_age.year == 1900:
            audit_log.append((
                "Participants", out_r, row_no, urn, "G", raw_age.strftime("%d-%m-%Y"), "1900-date age bug", f"Recovered integer {age_int}",
                "SOLVED (Auto)",
                "No action needed. Integer age was recovered and live DATEDIF formula applied.",
            ))

        raw_edc = ws_scr_in[f"K{r}"].value
        raw_scr = ws_scr_in[f"P{r}"].value
        raw_scr_g = ws_scr_in[f"Q{r}"].value
        rec_g_days = gest_wd_to_days(raw_scr_g)
        nbr_d = neighbor_median(idx)
        edc_dt = to_date(raw_edc) or extra.get("edc")
        scr_dt = to_date(raw_scr)

        if not is_dummy and (edc_dt or scr_dt):
            edc_cands = generate_date_candidates(raw_edc, True, 2026) if to_date(raw_edc) else [(edc_dt, None)]
            scr_cands = generate_date_candidates(raw_scr, True, 2026) if scr_dt else [(None, None)]
            if edc_dt and scr_dt and rec_g_days is not None:
                best, best_sc = None, 10**9
                for ec, er in edc_cands:
                    for sc, sr in scr_cands:
                        gd = calc_gest_days(ec, sc)
                        if gd is None or not (56 <= gd <= 294):
                            continue
                        ge = abs(gd - rec_g_days)
                        if ge > 2:
                            continue
                        sc_score = ge * 10 + ((0 if not er else (1 if "Year" not in er else 3)) + (0 if not sr else (1 if "Year" not in sr else 3))) * 4 + abs((sc - nbr_d).days) / 30.0
                        if sc_score < best_sc:
                            best_sc, best = sc_score, (ec, er, sc, sr)
                if best:
                    ec, er, sc, sr = best
                    if er:
                        audit_log.append((
                            "Participants", out_r, row_no, urn, "M", str(raw_edc), f"EDC repaired ({er})", ec.strftime("%d-%m-%Y"),
                            "SOLVED (Auto)",
                            "Already auto-repaired and verified against Gest (W.D). Optional: spot-check in ieMR if year shifted.",
                        ))
                        edc_dt = ec
                    if sr:
                        audit_log.append((
                            "Participants", out_r, row_no, urn, "P", str(raw_scr), f"Screening Date repaired ({sr})", sc.strftime("%d-%m-%Y"),
                            "SOLVED (Auto)",
                            "Already auto-repaired and verified against Gest (W.D). Optional: spot-check in ieMR if year shifted.",
                        ))
                        scr_dt = sc
                else:
                    og = calc_gest_days(edc_dt, scr_dt)
                    if og is None or abs(og - rec_g_days) > 2:
                        edc_ser = (edc_dt - date(1899, 12, 30)).days if edc_dt else 0
                        scr_ser = (scr_dt - date(1899, 12, 30)).days if scr_dt else 0
                        audit_log.append((
                            "Participants", out_r, row_no, urn, "M/P/Q", f"EDC={raw_edc}, Scr={raw_scr}, Gest={raw_scr_g}", "Unresolved Gest/Date mismatch", "Flagged; live Gest formula applied",
                            f'=IF(AND(ISNUMBER(Participants!Q{out_r}),OR(Participants!M{out_r}<>{edc_ser},Participants!P{out_r}<>{scr_ser})),"SOLVED","ACTION NEEDED")',
                            f"1. Check EDC & Screening_Date in ieMR for Participants row {out_r}. 2. Update wrong date in Master_Entry -> turns SOLVED. 3. If dates are correct (old Gest was a typo), type SOLVED in Col I.",
                        ))

        raw_cft = ws_scr_in[f"N{r}"].value
        cft_dt = to_date(raw_cft)
        if cft_dt and scr_dt and cft_dt > scr_dt + timedelta(days=14):
            sw = swap_day_month(cft_dt)
            if sw and (scr_dt - timedelta(days=90) <= sw <= scr_dt + timedelta(days=14)):
                audit_log.append((
                    "Participants", out_r, row_no, urn, "AA", str(raw_cft), "CFT Date DD/MM swap", sw.strftime("%d-%m-%Y"),
                    "SOLVED (Auto)",
                    "Already auto-repaired against Screening_Date.",
                ))
                cft_dt = sw

        raw_wd = ws_scr_in[f"Y{r}"].value
        raw_wd_g = ws_scr_in[f"Z{r}"].value
        wd_dt = to_date(raw_wd)
        rec_wd_days = gest_wd_to_days(raw_wd_g)
        if wd_dt:
            sw = swap_day_month(wd_dt)
            if sw:
                if edc_dt and rec_wd_days is not None:
                    if abs(calc_gest_days(edc_dt, sw) - rec_wd_days) <= 2 < abs(calc_gest_days(edc_dt, wd_dt) - rec_wd_days):
                        audit_log.append((
                            "Participants", out_r, row_no, urn, "AC", str(raw_wd), "Withdrawal DD/MM swap", sw.strftime("%d-%m-%Y"),
                            "SOLVED (Auto)", "Already auto-repaired against Withdrawal_Gest_WD.",
                        ))
                        wd_dt = sw
                elif scr_dt and wd_dt < scr_dt <= sw:
                    audit_log.append((
                        "Participants", out_r, row_no, urn, "AC", str(raw_wd), "Withdrawal < Screening (DD/MM swap)", sw.strftime("%d-%m-%Y"),
                        "SOLVED (Auto)", "Already auto-repaired against Screening_Date.",
                    ))
                    wd_dt = sw

        admin_note = clean_text(ws_scr_in[f"A{r}"].value, "note")
        decl_note = clean_text(ws_scr_in[f"X{r}"].value)
        combined_note = " | ".join([x for x in (admin_note, decl_note) if x]) or None

        ref_val = ws_scr_in[f"U{r}"].value
        if isinstance(ref_val, (date, datetime)):
            audit_log.append((
                "Participants", out_r, row_no, urn, "W", ref_val.strftime("%d-%m-%Y"), "Date in Referral_Made", "Manual check needed",
                f'=IF(OR(Participants!W{out_r}="Yes",Participants!W{out_r}="No"),"SOLVED","ACTION NEEDED")',
                f"1. Open Participants row {out_r} Col W (or Master_Entry). 2. Check ieMR if referral was made. 3. Replace date with Yes or No.",
            ))
            ref_val = ref_val.strftime("%d-%m-%Y")
        else:
            ref_val = clean_text(ref_val)

        fin_clean = f'TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(N{out_r}, "FIN:", ""), ".", " "), ",", " "))'
        fin_flags_expr = (
            f'IF(ISNUMBER(SEARCH("verbal", N{out_r})), "Verbal Consent; ", "") & '
            f'IF(ISNUMBER(SEARCH("unsuccessful", N{out_r})), "Unsuccessful Bloods; ", "") & '
            f'IF(ISNUMBER(SEARCH("butterfly", N{out_r})), "Butterfly Needle; ", "") & '
            f'IF(OR(ISNUMBER(SEARCH("no 36k", N{out_r})), ISNUMBER(SEARCH("no spot", N{out_r})), ISNUMBER(SEARCH("no room", Z{out_r}))), "No 36K/Growth Spot; ", "") & '
            f'IF(OR(ISNUMBER(SEARCH("fta", N{out_r})), ISNUMBER(SEARCH("fta", Z{out_r}))), "FTA; ", "")'
        )
        val_expr = (
            f'IF(AND(ISNUMBER(AC{out_r}), ISNUMBER(P{out_r}), AC{out_r}<P{out_r}), "ERR: Withdrawal date is before Screening date; ", "") & '
            f'IF(AND(ISNUMBER(AA{out_r}), ISNUMBER(P{out_r}), AA{out_r}>P{out_r}+14), "WARN: CFT date is >14 days after Screening; ", "") & '
            f'IF(AND(ISNUMBER(Q{out_r}), OR(Q{out_r}<10, Q{out_r}>38)), "WARN: Unusual Screening Gest (<10w or >38w); ", "") & '
            f'IF(AND(ISNUMBER(G{out_r}), G{out_r}<18), "WARN: Age is under 18; ", "") & '
            f'IF(AND(E{out_r}<>"", COUNTIF($E$3:$E${p_end_ref}, E{out_r})>1), "WARN: Duplicate URN (screened twice); ", "") & '
            f'IF(AND(O{out_r}<>"", A{out_r}=""), "TODO: Consented (FIN exists) - needs OPT_ID; ", "") & '
            f'IF(AND(ISNUMBER(AA{out_r}), AB{out_r}=""), "WARN: CFT date entered but Consent Y/N is blank; ", "")'
        )

        ws_part.append([
            opt_id, row_no, lname, fname, urn, dob_dt, build_age_fml(out_r, age_int),
            clean_text(ws_scr_in[f"H{r}"].value),
            clean_text(ws_scr_in[f"I{r}"].value, "cardiac"),
            clean_text(ws_scr_in[f"J{r}"].value),
            clean_text(ws_scr_in[f"L{r}"].value),
            extra.get("atsi"),
            edc_dt,
            clean_text(ws_scr_in[f"M{r}"].value),
            f'=IF(ISNUMBER(SEARCH("FIN", N{out_r})), LEFT({fin_clean}, FIND(" ", {fin_clean}&" ")-1), "")',
            scr_dt,
            f'=IF(OR(NOT(ISNUMBER(M{out_r})), NOT(ISNUMBER(P{out_r}))), "", IF(OR(280-(M{out_r}-P{out_r})<0, 280-(M{out_r}-P{out_r})>300), "ERR: Date", INT((280-(M{out_r}-P{out_r}))/7)+MOD(280-(M{out_r}-P{out_r}),7)/10))',
            clean_text(ws_scr_in[f"R{r}"].value),
            clean_text(ws_scr_in[f"S{r}"].value),
            clean_text(ws_scr_in[f"T{r}"].value),
            extra.get("consent_options"),
            extra.get("future_studies"),
            ref_val,
            clean_text(ws_scr_in[f"V{r}"].value),
            clean_text(ws_scr_in[f"W{r}"].value, "midwife"),
            combined_note,
            cft_dt,
            clean_text(ws_scr_in[f"O{r}"].value),
            wd_dt,
            f'=IF(OR(NOT(ISNUMBER(M{out_r})), NOT(ISNUMBER(AC{out_r}))), "", IF(OR(280-(M{out_r}-AC{out_r})<0, 280-(M{out_r}-AC{out_r})>300), "ERR: Date", INT((280-(M{out_r}-AC{out_r}))/7)+MOD(280-(M{out_r}-AC{out_r}),7)/10))',
            clean_text(ws_scr_in[f"AA{r}"].value),
            clean_text(ws_scr_in[f"AB{r}"].value),
            clean_text(ws_scr_in[f"AC{r}"].value, "midwife"),
            f'=IF(AND(E{out_r}="", B{out_r}=""), "", '
            f'IF(OR(ISNUMBER(AC{out_r}), ISNUMBER(SEARCH("withdraw", Z{out_r})), ISNUMBER(SEARCH("withdrew", Z{out_r}))), "Withdrawn", '
            f'IF(ISNUMBER(SEARCH("miscarr", Z{out_r})), "Miscarried", '
            f'IF(OR(ISNUMBER(SEARCH("ineligible", Z{out_r})), ISNUMBER(SEARCH("ineligible", N{out_r})), ISNUMBER(SEARCH("not for optima", N{out_r})), ISNUMBER(SEARCH("medicare", Z{out_r})), ISNUMBER(SEARCH("out of area", Z{out_r}))), "Ineligible", '
            f'IF(OR(ISNUMBER(SEARCH("declined", N{out_r})), ISNUMBER(SEARCH("declined", Z{out_r})), ISNUMBER(SEARCH("FTA ", Z{out_r}))), "Declined / Lost", '
            f'IF(OR(A{out_r}<>"", ISNUMBER(SEARCH("enrolled", N{out_r}))), "Consented & Enrolled", '
            f'IF(OR(ISNUMBER(SEARCH("consent", N{out_r})), ISNUMBER(SEARCH("enrol", N{out_r})), O{out_r}<>""), "Consented (Pending Enrol)", '
            f'IF(OR(ISNUMBER(SEARCH("no capacity", N{out_r})), ISNUMBER(SEARCH("no appt", Z{out_r})), ISNUMBER(SEARCH("no room", Z{out_r}))), "No Capacity / Appts", '
            f'IF(OR(N{out_r}<>"", Z{out_r}<>""), "Follow-up / Declined", "Incomplete")))))))))',
            f'=IF(OR(A{out_r}<>"", ISNUMBER(SEARCH("enrolled", N{out_r}))), "Enrolled", '
            f'IF(ISNUMBER(SEARCH("20K", N{out_r})), "Enrol at 20K", '
            f'IF(ISNUMBER(SEARCH("36K", N{out_r})), "Enrol at 36K", '
            f'IF(ISNUMBER(SEARCH("35K", N{out_r})), "Enrol at 35K", ""))))',
            f'=IF(TRIM({fin_flags_expr})="", "", TRIM({fin_flags_expr}))',
            f'=IF(A{out_r}="", "", _xlfn.XLOOKUP(A{out_r}, {rng("CFT_Tracking","A",2,1000)}, {rng("CFT_Tracking","G",2,1000)}, "Not in CFT Sheet"))',
            f'=IF(TRIM({val_expr})="", "OK", TRIM({val_expr}))',
        ])
        for f_col in ("G", "O", "Q", "AD", "AH", "AI", "AJ", "AK", "AL"):
            ws_part[f"{f_col}{out_r}"].fill = FORMULA_FILL
        out_r += 1

    for opt_id, extra in act_extra_by_opt.items():
        if opt_id:
            all_opt_ids.add(opt_id)
        if opt_id and opt_id not in matched_opts_in_participants:
            audit_log.append((
                "Participants", out_r, "", extra.get("urn"), "A/E", opt_id, "OPT_ID in Activity not matched in Screening log", "Added row to Participants",
                f'=IF(ISNUMBER(SEARCH("Added from Activity",Participants!AL{out_r})),"ACTION NEEDED","SOLVED")',
                f"1. Check URN {extra.get('urn')} ({opt_id}) in Screening log & ieMR. 2. If test row (OPT-10-000), delete row in Participants & Clinical_Visits; else change Participants row {out_r} Col AL to OK.",
            ))
            ws_part.append([
                opt_id, None, extra.get("last_name"), extra.get("first_name"), extra.get("urn"),
                extra.get("dob"), build_age_fml(out_r, None),
                None, None, None, None, extra.get("atsi"), extra.get("edc"),
                "Added from Activity tracking", "", None, "",
                None, None, None, extra.get("consent_options"), extra.get("future_studies"),
                None, None, None, None, None, None, None, "", None, None, None,
                "Consented & Enrolled", "Enrolled", "",
                f'=IF(A{out_r}="", "", _xlfn.XLOOKUP(A{out_r}, {rng("CFT_Tracking","A",2,1000)}, {rng("CFT_Tracking","G",2,1000)}, "Not in CFT Sheet"))',
                "WARN: Added from Activity (not in Screening log)",
            ])
            for f_col in ("G", "O", "Q", "AD", "AH", "AI", "AJ", "AK", "AL"):
                ws_part[f"{f_col}{out_r}"].fill = FORMULA_FILL
            out_r += 1

    p_max = out_r - 1
    p_end_ref = max(p_max + 200, p_end_ref)

    ws_part.auto_filter.ref = f"A2:AL{p_max}"
    ws_part.freeze_panes = "F3"
    ws_part.conditional_formatting.add(f"E3:E{p_end_ref}", FormulaRule(formula=[f'AND(E3<>"", COUNTIF($E$3:$E${p_end_ref}, E3)>1)'], fill=WARN_FILL_CF, font=WARN_FONT))
    for cf_col in ("G", "Q", "AD", "AL"):
        add_status_cf(ws_part, f"{cf_col}3:{cf_col}{p_end_ref}", f"{cf_col}3")
    add_row_alert_cf(
        ws_part, "AL", p_end_ref,
        err_formula='OR(ISNUMBER(SEARCH("ERR",$AL3)),ISNUMBER(SEARCH("ERR",$G3)),ISNUMBER(SEARCH("ERR",$Q3)),ISNUMBER(SEARCH("ERR",$AD3)))',
        warn_formula='AND($AL3<>"",$AL3<>"OK",NOT(ISNUMBER(SEARCH("ERR",$AL3))))',
        start_row=3,
    )

    p_widths = {
        "A": 14, "B": 24, "C": 16, "D": 16, "E": 14, "F": 14, "G": 10,
        "H": 14, "I": 16, "J": 12, "K": 16, "L": 18, "M": 14, "N": 34,
        "O": 14, "P": 15, "Q": 14, "R": 12, "S": 15, "T": 16, "U": 24,
        "V": 16, "W": 14, "X": 15, "Y": 16, "Z": 34, "AA": 16, "AB": 14,
        "AC": 15, "AD": 16, "AE": 28, "AF": 18, "AG": 16, "AH": 24, "AI": 16,
        "AJ": 26, "AK": 20, "AL": 44,
    }
    for col_l, w in p_widths.items():
        ws_part.column_dimensions[col_l].width = w

    part_editable = ["A", "B", "C", "D", "E", "F", "H", "I", "J", "K", "L", "M", "N", "P", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AE", "AF", "AG"]
    apply_sheet_protection(ws_part, part_editable, 3, p_end_ref, date_cols=("F", "M", "P", "AA", "AC"), dec_cols=("Q", "AD"), int_cols=("E", "G"))

    # --------------------------------------------------------------------------
    # STEP 4: LAB_SAMPLES (Cols A..V, including RNA_Tubes at R)
    # --------------------------------------------------------------------------
    lab_headers = [
        "Sample_Visit_Key", "OPT_ID", "Linked_URN", "Timepoint", "Sample_Date",
        "Blood_Collection_Time", "Plasma_Spin_Start", "Plasma_Aliquots", "Plasma_Sample_ID",
        "Plasma_Location", "Auto_Plasma_Loc", "Serum_Spin_Start", "Serum_Aliquots",
        "Serum_Sample_ID", "Serum_Location", "Auto_Serum_Loc", "RNA_Sample_ID",
        "RNA_Tubes", "RNA_Location", "Auto_RNA_Loc", "Participant_Visit_Count", "Centrifuge_Time_Check",
    ]
    ws_lab.append(lab_headers)
    style_header_row(ws_lab, 1, len(lab_headers), CLR_LAB)

    box_entries = []
    lr = 2
    if ws_smp_in:
        for r in range(9, ws_smp_in.max_row + 1):
            opt_id = normalise_opt_id(ws_smp_in[f"C{r}"].value)
            s_dt = to_date(ws_smp_in[f"B{r}"].value)
            if not opt_id and not s_dt:
                continue
            if opt_id:
                all_opt_ids.add(opt_id)
            tp = ws_smp_in[f"D{r}"].value
            t_coll = to_time_val(ws_smp_in[f"E{r}"].value)
            t_p = to_time_val(ws_smp_in[f"F{r}"].value)
            p_qty = ws_smp_in[f"G{r}"].value
            p_loc = normalise_box_loc(clean_text(ws_smp_in[f"I{r}"].value))
            t_s = to_time_val(ws_smp_in[f"J{r}"].value)
            s_qty = ws_smp_in[f"K{r}"].value
            s_loc = normalise_box_loc(clean_text(ws_smp_in[f"M{r}"].value))
            r_loc = normalise_box_loc(clean_text(ws_smp_in[f"O{r}"].value))
            r_qty = 1 if r_loc else None

            if t_coll:
                c_mins = t_coll.hour * 60 + t_coll.minute
                for lbl, tv, cl in (("Plasma", t_p, "G"), ("Serum", t_s, "L")):
                    if tv:
                        sm = tv.hour * 60 + tv.minute
                        if sm < c_mins:
                            audit_log.append((
                                "Lab_Samples", lr, "", opt_id, cl, tv.strftime("%H:%M"),
                                f"{lbl} spin < collection ({t_coll.strftime('%H:%M')})", "ERR flagged",
                                f'=IF(Lab_Samples!V{lr}="OK","SOLVED",IF(ISNUMBER(SEARCH("ERR",Lab_Samples!V{lr})),"ACTION NEEDED","SOLVED (Lag >4h Info)"))',
                                f"1. Check paper runsheet for {opt_id} T{tp}. 2. Fix AM/PM typo (e.g. 01:42 -> 13:42) or Collection Time in Lab_Samples row {lr} / Master_Entry.",
                            ))
                        elif (sm - c_mins) > 240:
                            audit_log.append((
                                "Lab_Samples", lr, "", opt_id, cl, tv.strftime("%H:%M"),
                                f"{lbl} spin > 4h after collection ({t_coll.strftime('%H:%M')})", "WARN flagged",
                                f'=IF(Lab_Samples!V{lr}="OK","SOLVED","SOLVED (Lag >4h Info)")',
                                f"Informational QC: {lbl} spin lag >4h. Check runsheet only if spin/collection time looks mistyped.",
                            ))
            elif t_p or t_s:
                audit_log.append((
                    "Lab_Samples", lr, "", opt_id, "F", "",
                    "Spin time recorded without Blood Collection Time", "WARN flagged",
                    f'=IF(ISNUMBER(Lab_Samples!F{lr}),"SOLVED","ACTION NEEDED")',
                    f"1. Check paper runsheet for Lab_Samples row {lr} ({opt_id} T{tp}). 2. Enter Blood_Collection_Time (HH:MM) in Col F or Master_Entry.",
                ))

            if lr == 2:
                p_prev = "0"
                s_prev = "0"
                r_prev = "0"
            else:
                p_prev = f'IFERROR(LOOKUP(2,1/(Cryobox_Live_Calc!$E$2:E{lr-1}>0),Cryobox_Live_Calc!$E$2:E{lr-1}),0)'
                s_prev = f'IFERROR(LOOKUP(2,1/(Cryobox_Live_Calc!$I$2:I{lr-1}>0),Cryobox_Live_Calc!$I$2:I{lr-1}),0)'
                r_prev = f'IFERROR(LOOKUP(2,1/(Cryobox_Live_Calc!$N$2:N{lr-1}>0),Cryobox_Live_Calc!$N$2:N{lr-1}),0)'

            p_start = f'"P."&TEXT(INT(({p_prev})/100)+1,"000")&"."&CHAR(65+INT(MOD({p_prev},100)/10))&(MOD({p_prev},10)+1)'
            p_end = f'"P."&TEXT(INT(({p_prev}+H{lr}-1)/100)+1,"000")&"."&CHAR(65+INT(MOD({p_prev}+H{lr}-1,100)/10))&(MOD({p_prev}+H{lr}-1,10)+1)'
            s_start_e = f'"S."&TEXT(INT(({s_prev})/100)+1,"000")&"."&CHAR(65+INT(MOD({s_prev},100)/10))&(MOD({s_prev},10)+1)'
            s_end_e = f'"S."&TEXT(INT(({s_prev}+M{lr}-1)/100)+1,"000")&"."&CHAR(65+INT(MOD({s_prev}+M{lr}-1,100)/10))&(MOD({s_prev}+M{lr}-1,10)+1)'
            r_start = f'"R."&TEXT(INT(({r_prev})/49)+1,"000")&"."&CHAR(65+INT(MOD({r_prev},49)/7))&(MOD(MOD({r_prev},49),7)+1)'
            r_end = f'"R."&TEXT(INT(({r_prev}+R{lr}-1)/49)+1,"000")&"."&CHAR(65+INT(MOD({r_prev}+R{lr}-1,49)/7))&(MOD(MOD({r_prev}+R{lr}-1,49),7)+1)'

            chk_expr = (
                f'IF(G{lr}="", "", IF(G{lr}<F{lr}, IF((G{lr}+0.5)>=F{lr}, "ERR Plasma: Spin < Collection (likely AM/PM typo); ", "ERR Plasma: Spin time is earlier than Collection; "), IF((G{lr}-F{lr})*24>4, "WARN Plasma: >4h delay from collection to spin; ", ""))) & '
                f'IF(L{lr}="", "", IF(L{lr}<F{lr}, IF((L{lr}+0.5)>=F{lr}, "ERR Serum: Spin < Collection (likely AM/PM typo); ", "ERR Serum: Spin time is earlier than Collection; "), IF((L{lr}-F{lr})*24>4, "WARN Serum: >4h delay from collection to spin; ", "")))'
            )

            ws_lab.append([
                f'=IF(B{lr}="", "", B{lr}&"_T"&D{lr})',
                opt_id,
                f'=IF(B{lr}="", "", _xlfn.XLOOKUP(B{lr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","E",3,p_end_ref)}, "Unmatched"))',
                tp, s_dt, t_coll, t_p, p_qty,
                f'=IF(OR(B{lr}="", H{lr}="", H{lr}<=0), "", IF(H{lr}=1, "0"&RIGHT(B{lr},3)&"."&D{lr}&".P1", "0"&RIGHT(B{lr},3)&"."&D{lr}&".P1 - 0"&RIGHT(B{lr},3)&"."&D{lr}&".P"&H{lr}))',
                p_loc,
                f'=IF(OR(H{lr}="", H{lr}<=0), "", IF(H{lr}=1, {p_start}, {p_start}&" - "&{p_end}))',
                t_s, s_qty,
                f'=IF(OR(B{lr}="", M{lr}="", M{lr}<=0), "", IF(M{lr}=1, "0"&RIGHT(B{lr},3)&"."&D{lr}&".S1", "0"&RIGHT(B{lr},3)&"."&D{lr}&".S1 - 0"&RIGHT(B{lr},3)&"."&D{lr}&".S"&M{lr}))',
                s_loc,
                f'=IF(OR(M{lr}="", M{lr}<=0), "", IF(M{lr}=1, {s_start_e}, {s_start_e}&" - "&{s_end_e}))',
                f'=IF(OR(B{lr}="", R{lr}="", R{lr}<=0), "", IF(R{lr}=1, "0"&RIGHT(B{lr},3)&"."&D{lr}&".R1", "0"&RIGHT(B{lr},3)&"."&D{lr}&".R1 - 0"&RIGHT(B{lr},3)&"."&D{lr}&".R"&R{lr}))',
                r_qty,
                r_loc,
                f'=IF(OR(R{lr}="", R{lr}<=0), "", IF(R{lr}=1, {r_start}, {r_start}&" - "&{r_end}))',
                f'=IF(B{lr}="", "", COUNTIF($B:$B, B{lr}))',
                f'=IF(AND(F{lr}="", G{lr}="", L{lr}=""), "", IF(F{lr}="", "WARN: Spin logged without Collection Time", IF(TRIM({chk_expr})="", "OK", TRIM({chk_expr}))))',
            ])
            for f_c in ("A", "C", "I", "K", "N", "P", "Q", "T", "U", "V"):
                ws_lab[f"{f_c}{lr}"].fill = FORMULA_FILL
            for col_let_loc, live_col, loc_str in (("J", "D", p_loc), ("O", "H", s_loc), ("S", "L", r_loc)):
                if loc_str:
                    box_entries.append((opt_id or f"Row{lr}", tp, loc_str, lr, col_let_loc, live_col))
            lr += 1

    l_max = max(lr - 1, 2)
    l_end_ref = max(l_max + 300, l_end_ref)
    ws_lab.auto_filter.ref = f"A1:V{l_max}"
    ws_lab.freeze_panes = "E2"
    add_status_cf(ws_lab, f"C2:C{l_end_ref}", "C2")
    add_status_cf(ws_lab, f"V2:V{l_end_ref}", "V2")
    add_row_alert_cf(ws_lab, "V", l_end_ref, err_formula='ISNUMBER(SEARCH("ERR",$V2))', warn_formula='OR(ISNUMBER(SEARCH("WARN",$V2)),$C2="Unmatched")')
    for c_i, w in enumerate([18, 14, 14, 11, 14, 14, 14, 12, 22, 20, 20, 14, 12, 22, 20, 20, 18, 12, 18, 18, 14, 50], start=1):
        ws_lab.column_dimensions[get_column_letter(c_i)].width = w

    apply_sheet_protection(ws_lab, ["B", "D", "E", "F", "G", "H", "J", "L", "M", "O", "R", "S"], 2, l_end_ref, date_cols=("E",), time_cols=("F", "G", "L"), int_cols=("C", "D", "H", "M", "R", "U"))

    # --------------------------------------------------------------------------
    # STEP 5: CLINICAL_VISITS (Cols A..AR, including Validation_Check in AR)
    # --------------------------------------------------------------------------
    vis_headers = [
        "OPT_ID", "Participant_Name", "Linked_URN", "Linked_EDC",
        "Enrol_Appt_Date", "Enrol_Gest_WD", "CFTs_Location", "USS", "Enrol_ieMR", "Enrol_Midwife", "Enrol_REDCap",
        "V1_Appt_DateTime", "V1_Gest_WD", "V1_RNA_Tubes", "V1_Plasma_Aliquots", "V1_Serum_Aliquots", "V1_ieMR", "V1_Midwife", "V1_REDCap",
        "V2_Appt_DateTime", "V2_Gest_WD", "V2_BP", "V2_RNA_Tubes", "V2_Plasma_Aliquots", "V2_Serum_Aliquots", "V2_ieMR", "V2_Midwife", "V2_REDCap",
        "V3_Appt_DateTime", "V3_Gest_WD", "V3_RNA_Tubes", "V3_Plasma_Aliquots", "V3_Serum_Aliquots", "V3_ieMR", "V3_Midwife", "V3_REDCap",
        "Delivery_Date", "Delivery_Gest_WD", "Mode_of_Delivery", "Placental_Complications", "Delivery_ieMR", "Delivery_Midwife", "Delivery_REDCap",
        "Validation_Check",
    ]
    ws_vis.append(vis_headers)
    style_header_row(ws_vis, 1, len(vis_headers), CLR_VIS)

    v_end_ref = max(len(act_rows) + 201, 1000)
    vr = 2
    for row in act_rows:
        opt_id = row["opt_id"]
        if opt_id:
            all_opt_ids.add(opt_id)

        def gest_f(dt_col):
            return (
                f'=IF(OR(NOT(ISNUMBER(D{vr})), NOT(ISNUMBER({dt_col}{vr}))), "", '
                f'IF(OR(280-(INT(D{vr})-INT({dt_col}{vr}))<0, 280-(INT(D{vr})-INT({dt_col}{vr}))>310), "ERR: Date", '
                f'INT((280-(INT(D{vr})-INT({dt_col}{vr})))/7)+MOD(280-(INT(D{vr})-INT({dt_col}{vr})),7)/10))'
            )

        def rna_f(tp):
            return f'=IF(A{vr}="", "", SUMIFS({rng("Lab_Samples","R",2,l_end_ref)}, {rng("Lab_Samples","B",2,l_end_ref)}, A{vr}, {rng("Lab_Samples","D",2,l_end_ref)}, {tp}))'

        def pls_f(tp):
            return f'=IF(A{vr}="", "", SUMIFS({rng("Lab_Samples","H",2,l_end_ref)}, {rng("Lab_Samples","B",2,l_end_ref)}, A{vr}, {rng("Lab_Samples","D",2,l_end_ref)}, {tp}))'

        def ser_f(tp):
            return f'=IF(A{vr}="", "", SUMIFS({rng("Lab_Samples","M",2,l_end_ref)}, {rng("Lab_Samples","B",2,l_end_ref)}, A{vr}, {rng("Lab_Samples","D",2,l_end_ref)}, {tp}))'

        vis_val_expr = (
            f'IF(C{vr}="Unmatched", "ERR: OPT_ID not in Participants (Fix: add OPT_ID in Participants or fix Col A here); ", "") & '
            f'IF(AND(A{vr}<>"", COUNTIF($A$2:$A${v_end_ref}, A{vr})>1), "ERR: Duplicate OPT_ID in Clinical_Visits (Fix: merge or remove duplicate row); ", "") & '
            f'IF(AND(C{vr}<>"Unmatched", NOT(ISNUMBER(D{vr})), OR(ISNUMBER(E{vr}), ISNUMBER(L{vr}), ISNUMBER(T{vr}), ISNUMBER(AC{vr}), ISNUMBER(AK{vr}))), "WARN: Missing EDC in Participants (Fix: enter EDC via Master_Entry to calc Gest); ", "") & '
            f'IF(ISNUMBER(SEARCH("ERR", F{vr})), "ERR: Enrol date invalid vs EDC (Fix: check Col E or EDC in Participants); ", "") & '
            f'IF(ISNUMBER(SEARCH("ERR", M{vr})), "ERR: V1 date invalid vs EDC (Fix: check Col L or EDC in Participants); ", IF(AND(ISNUMBER(M{vr}), OR(M{vr}<10, M{vr}>16)), "WARN: V1 Gest outside 10-16w (Fix: verify Col L V1 DateTime or EDC); ", "")) & '
            f'IF(ISNUMBER(SEARCH("ERR", U{vr})), "ERR: V2 date invalid vs EDC (Fix: check Col T or EDC in Participants); ", IF(AND(ISNUMBER(U{vr}), OR(U{vr}<18, U{vr}>26)), "WARN: V2 Gest outside 18-26w (Fix: verify Col T V2 DateTime or EDC); ", "")) & '
            f'IF(ISNUMBER(SEARCH("ERR", AD{vr})), "ERR: V3 date invalid vs EDC (Fix: check Col AC or EDC in Participants); ", IF(AND(ISNUMBER(AD{vr}), OR(AD{vr}<32, AD{vr}>40)), "WARN: V3 Gest outside 32-40w (Fix: verify Col AC V3 DateTime or EDC); ", "")) & '
            f'IF(ISNUMBER(SEARCH("ERR", AL{vr})), "ERR: Delivery date invalid vs EDC (Fix: check Col AK or EDC); ", IF(AND(ISNUMBER(AL{vr}), OR(AL{vr}<20, AL{vr}>43)), "WARN: Delivery Gest unusual <20w or >43w (Fix: verify Col AK or EDC); ", "")) & '
            f'IF(AND(ISNUMBER(T{vr}), ISNUMBER(L{vr}), INT(T{vr})<INT(L{vr})), "ERR: V2 date is before V1 (Fix: check Col L & Col T dates); ", "") & '
            f'IF(AND(ISNUMBER(AC{vr}), ISNUMBER(T{vr}), INT(AC{vr})<INT(T{vr})), "ERR: V3 date is before V2 (Fix: check Col T & Col AC dates); ", "") & '
            f'IF(AND(ISNUMBER(AK{vr}), OR(AND(ISNUMBER(L{vr}), INT(AK{vr})<INT(L{vr})), AND(ISNUMBER(E{vr}), INT(AK{vr})<INT(E{vr})))), "ERR: Delivery date is before Enrol/V1 (Fix: check Col AK); ", "") & '
            f'IF(AND(NOT(ISNUMBER(L{vr})), SUM(N{vr}:P{vr})>0), "WARN: V1 samples exist in Lab_Samples but V1 DateTime blank (Fix: enter Col L); ", "") & '
            f'IF(AND(NOT(ISNUMBER(T{vr})), SUM(W{vr}:Y{vr})>0), "WARN: V2 samples exist in Lab_Samples but V2 DateTime blank (Fix: enter Col T); ", "") & '
            f'IF(AND(NOT(ISNUMBER(AC{vr})), SUM(AE{vr}:AG{vr})>0), "WARN: V3 samples exist in Lab_Samples but V3 DateTime blank (Fix: enter Col AC); ", "")'
        )

        ws_vis.append([
            opt_id,
            f'=IF(A{vr}="", "", IFERROR(_xlfn.XLOOKUP(A{vr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","C",3,p_end_ref)}) & " " & _xlfn.XLOOKUP(A{vr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","D",3,p_end_ref)}), ""))',
            f'=IF(A{vr}="", "", _xlfn.XLOOKUP(A{vr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","E",3,p_end_ref)}, "Unmatched"))',
            f'=IF(A{vr}="", "", _xlfn.XLOOKUP(A{vr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","M",3,p_end_ref)}, ""))',
            row["enrol_appt"], gest_f("E"), row["cfts_loc"], row["uss"], row["enrol_iemr"], row["enrol_mw"], row["enrol_redcap"],
            row["v1_dt"], gest_f("L"), rna_f(1), pls_f(1), ser_f(1), row["v1_iemr"], row["v1_mw"], row["v1_redcap"],
            row["v2_dt"], gest_f("T"), row["v2_bp"], rna_f(2), pls_f(2), ser_f(2), row["v2_iemr"], row["v2_mw"], row["v2_redcap"],
            row["v3_dt"], gest_f("AC"), rna_f(3), pls_f(3), ser_f(3), row["v3_iemr"], row["v3_mw"], row["v3_redcap"],
            row["del_dt"], gest_f("AK"), row["del_mode"], row["plac_comp"], row["del_iemr"], row["del_mw"], row["del_redcap"],
            f'=IF(A{vr}="", "", IF(TRIM({vis_val_expr})="", "OK", TRIM({vis_val_expr})))',
        ])
        for f_c in ("B", "C", "D", "F", "M", "N", "O", "P", "U", "W", "X", "Y", "AD", "AE", "AF", "AG", "AL", "AR"):
            ws_vis[f"{f_c}{vr}"].fill = FORMULA_FILL
        vr += 1

    v_max = max(vr - 1, 2)
    v_end_ref = max(v_max + 200, v_end_ref)
    ws_vis.auto_filter.ref = f"A1:AR{v_max}"
    ws_vis.freeze_panes = "E2"
    add_status_cf(ws_vis, f"C2:C{v_end_ref}", "C2")
    for g_c in ("F", "M", "U", "AD", "AL", "AR"):
        add_status_cf(ws_vis, f"{g_c}2:{g_c}{v_end_ref}", f"{g_c}2")
    add_row_alert_cf(
        ws_vis, "AR", v_end_ref,
        err_formula='ISNUMBER(SEARCH("ERR",$AR2))',
        warn_formula='AND($AR2<>"",$AR2<>"OK",NOT(ISNUMBER(SEARCH("ERR",$AR2))))',
    )
    for c_i in range(1, len(vis_headers)):
        ws_vis.column_dimensions[get_column_letter(c_i)].width = 17
    ws_vis.column_dimensions["AR"].width = 58

    vis_editable = ["A", "E", "G", "H", "I", "J", "K", "L", "Q", "R", "S", "T", "V", "Z", "AA", "AB", "AC", "AH", "AI", "AJ", "AK", "AM", "AN", "AO", "AP", "AQ"]
    apply_sheet_protection(ws_vis, vis_editable, 2, v_end_ref, date_cols=("D", "E", "AK"), dec_cols=("F", "M", "U", "AD", "AL"))
    for dt_c in ("L", "T", "AC"):
        for rr in range(2, v_end_ref + 1):
            ws_vis[f"{dt_c}{rr}"].number_format = "dd-mm-yyyy hh:mm;;"

    # --------------------------------------------------------------------------
    # STEP 6: CFT_TRACKING (Cols A..H)
    # --------------------------------------------------------------------------
    cft_headers = [
        "OPT_ID", "Month_Label", "Linked_URN", "Date_of_CFTs_at_QH",
        "Consents_to_CFTs", "Request_Sent_Path_Qld", "CFTs_Retrieved_Path_Qld", "CFT_Date_Sync_Check",
    ]
    ws_cft.append(cft_headers)
    style_header_row(ws_cft, 1, len(cft_headers), CLR_CFT)

    ws_cft_in = wb_in["CFTs consent Monthly 2026"] if "CFTs consent Monthly 2026" in wb_in.sheetnames else None
    cr = 2
    current_month = "2026"
    if ws_cft_in:
        for r in range(1, ws_cft_in.max_row + 1):
            a_val = ws_cft_in[f"A{r}"].value
            if isinstance(a_val, (date, datetime)):
                current_month = a_val.strftime("%b %Y")
                continue
            opt_id = normalise_opt_id(a_val)
            if not opt_id:
                continue
            all_opt_ids.add(opt_id)
            c_dt = to_date(ws_cft_in[f"C{r}"].value)
            p_cft_lk = f'_xlfn.XLOOKUP(A{cr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","AA",3,p_end_ref)}, "")'
            sync_fml = (
                f'=IF(A{cr}="", "", IF(C{cr}="Unmatched", "ERR: OPT_ID not found in Participants", '
                f'IF(AND(NOT(ISNUMBER(D{cr})), NOT(ISNUMBER({p_cft_lk}))), "OK", '
                f'IF(NOT(ISNUMBER(D{cr})), "WARN: Missing CFT date here (Participants has "&TEXT({p_cft_lk},"dd-mm-yyyy")&")", '
                f'IF(NOT(ISNUMBER({p_cft_lk})), "WARN: Missing CFT date on Participants tab", '
                f'IF({p_cft_lk}<>D{cr}, "WARN: Date mismatch (Participants has "&TEXT({p_cft_lk},"dd-mm-yyyy")&")", "OK"))))))'
            )
            ws_cft.append([
                opt_id, current_month,
                f'=IF(A{cr}="", "", _xlfn.XLOOKUP(A{cr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","E",3,p_end_ref)}, "Unmatched"))',
                c_dt,
                f'=IF(A{cr}="", "", _xlfn.XLOOKUP(A{cr}, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","AB",3,p_end_ref)}, ""))',
                clean_text(ws_cft_in[f"D{r}"].value),
                clean_text(ws_cft_in[f"E{r}"].value),
                sync_fml,
            ])
            for f_c in ("C", "E", "H"):
                ws_cft[f"{f_c}{cr}"].fill = FORMULA_FILL
            cr += 1

    c_max = max(cr - 1, 2)
    c_end_ref = max(c_max + 200, 1000)
    ws_cft.auto_filter.ref = f"A1:H{c_max}"
    ws_cft.freeze_panes = "A2"
    add_status_cf(ws_cft, f"C2:C{c_end_ref}", "C2")
    add_status_cf(ws_cft, f"H2:H{c_end_ref}", "H2")
    add_row_alert_cf(ws_cft, "H", c_end_ref, warn_formula='OR($C2="Unmatched",ISNUMBER(SEARCH("WARN",$H2)))')
    for c_i, w in enumerate([14, 14, 14, 18, 16, 22, 22, 48], start=1):
        ws_cft.column_dimensions[get_column_letter(c_i)].width = w
    apply_sheet_protection(ws_cft, ["A", "B", "D", "F", "G"], 2, c_end_ref, date_cols=("D",))

    # --------------------------------------------------------------------------
    # STEP 7: VALIDATION LISTS & STRICT DATA VALIDATIONS
    # --------------------------------------------------------------------------
    ws_lists.append([
        "Yes_No", "Consent_Type", "Midwives", "Timepoints", "Cryobox_IDs",
        "OPT_ID_List", "Master_YesNo", "Master_Consent", "Master_Midwives", "Source_Sheet_Filter",
        "Participants_Filter",
    ])
    list_rows = [
        ("Yes", "Yes", "Jen", 1, "", "", "Yes", "Yes", "Jen", "All", "All"),
        ("No", "Verbal", "Amy", 2, "", "", "No", "Verbal", "Amy", "Participants", "Enrolled (Has OPT ID)"),
        ("", "No", "Maryann", 3, "", "", "CLEAR", "No", "Maryann", "Clinical_Visits", "Unenrolled (No OPT ID)"),
        ("", "", "Shelley", "", "", "", "", "CLEAR", "Shelley", "Lab_Samples", "Consented (Signed/Verbal)"),
        ("", "", "Gina", "", "", "", "", "", "Gina", "CFT_Tracking", "Consented (Pending Enrol)"),
        ("", "", "Bec", "", "", "", "", "", "Bec", "Auto-Calculated", ""),
        ("", "", "", "", "", "", "", "", "CLEAR", "", ""),
    ]
    for row in list_rows:
        ws_lists.append(list(row))

    def make_date_dv(top_cell, include_time=False, allow_clear=False):
        core = f'AND(ISNUMBER({top_cell}),{top_cell}>DATE(1950,1,1),{top_cell}<DATE(2050,1,1))'
        fml = f'=OR(LOWER({top_cell})="clear",{core})' if allow_clear else f'={core}'
        dv = DataValidation(type="custom", formula1=fml, allow_blank=True, showErrorMessage=True, showInputMessage=True)
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid Date/Time" if include_time else "Invalid Date"
        if include_time:
            dv.error = "Enter a valid date/time (e.g. 02-02-2026 14:30) between 1950 and 2050."
            dv.promptTitle = "Format: DD-MM-YYYY HH:MM (24hr)"
            dv.prompt = "Enter as DD-MM-YYYY HH:MM (24hr time, e.g. 02-02-2026 14:30)."
        else:
            dv.error = "Enter a valid date (e.g. 04-12-2006) between 1950 and 2050."
            dv.promptTitle = "Format: DD-MM-YYYY"
            dv.prompt = "Enter date as DD-MM-YYYY (e.g. 04-08-2026)."
        return dv

    def add_validations_to_sheet(ws, yn_cols=(), yn_warn_cols=(), con_cols=(), mw_cols=(), dt_cols=(), dt_time_cols=(), tp_cols=(), time_cols=(), qty_cols=(), opt_cols=(), start_r=2, end_r=1000):
        if yn_cols:
            dv = DataValidation(type="list", formula1="=Validation_Lists!$A$2:$A$3", allow_blank=True, showErrorMessage=True)
            dv.errorTitle, dv.error = "Invalid Entry", "Select Yes or No from the dropdown."
            ws.add_data_validation(dv)
            for c in yn_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if yn_warn_cols:
            dv = DataValidation(type="list", formula1="=Validation_Lists!$A$2:$A$3", allow_blank=True, showErrorMessage=True)
            dv.errorStyle = "warning"
            dv.errorTitle, dv.error = "Check Value", "Expected Yes or No."
            ws.add_data_validation(dv)
            for c in yn_warn_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if con_cols:
            dv = DataValidation(type="list", formula1="=Validation_Lists!$B$2:$B$4", allow_blank=True, showErrorMessage=True)
            dv.errorTitle, dv.error = "Invalid Consent", "Select Yes, Verbal, or No."
            ws.add_data_validation(dv)
            for c in con_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if mw_cols:
            dv = DataValidation(type="list", formula1="=Validation_Lists!$C$2:$C$7", allow_blank=True, showErrorMessage=True)
            dv.errorStyle = "warning"
            dv.errorTitle, dv.error = "Midwife Name", "Select a midwife from the dropdown."
            ws.add_data_validation(dv)
            for c in mw_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if dt_cols:
            for c in dt_cols:
                dv = make_date_dv(f"{c}{start_r}", include_time=False)
                ws.add_data_validation(dv)
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if dt_time_cols:
            for c in dt_time_cols:
                dv = make_date_dv(f"{c}{start_r}", include_time=True)
                ws.add_data_validation(dv)
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if tp_cols:
            dv = DataValidation(type="list", formula1="=Validation_Lists!$D$2:$D$4", allow_blank=True, showErrorMessage=True)
            dv.errorTitle, dv.error = "Invalid Timepoint", "Select 1, 2, or 3."
            ws.add_data_validation(dv)
            for c in tp_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if time_cols:
            dv = DataValidation(type="time", operator="between", formula1="0", formula2="0.99999", allow_blank=True, showErrorMessage=True, showInputMessage=True)
            dv.errorTitle, dv.error = "Invalid Time", "Enter 24-hour time as HH:MM (e.g. 14:30)."
            dv.promptTitle, dv.prompt = "Format: HH:MM (24hr)", "Enter 24-hour time as HH:MM (e.g. 14:30)."
            ws.add_data_validation(dv)
            for c in time_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if qty_cols:
            dv = DataValidation(type="whole", operator="between", formula1="0", formula2="20", allow_blank=True, showErrorMessage=True)
            dv.errorTitle, dv.error = "Invalid Count", "Enter a whole number between 0 and 20."
            ws.add_data_validation(dv)
            for c in qty_cols:
                dv.add(f"{c}{start_r}:{c}{end_r}")
        if opt_cols:
            for c in opt_cols:
                dv = DataValidation(type="custom", formula1=f'=OR({c}{start_r}="", LEFT({c}{start_r},7)="OPT-10-")', allow_blank=True, showErrorMessage=True)
                dv.errorStyle = "warning"
                dv.errorTitle, dv.error = "OPT Format Warning", "Use format OPT-10-001."
                ws.add_data_validation(dv)
                dv.add(f"{c}{start_r}:{c}{end_r}")

    dv_part_flt = DataValidation(type="list", formula1="=Validation_Lists!$K$2:$K$6", allow_blank=False, showErrorMessage=True)
    ws_part.add_data_validation(dv_part_flt)
    dv_part_flt.add("B1")

    add_validations_to_sheet(ws_part, yn_cols=("H", "I", "J", "K", "R", "S", "V", "X", "AB"), yn_warn_cols=("W",), con_cols=("T",), mw_cols=("Y", "AG"), dt_cols=("F", "M", "P", "AA", "AC"), opt_cols=("A",), start_r=3, end_r=p_end_ref)
    add_validations_to_sheet(ws_vis, yn_warn_cols=("I", "K", "Q", "S", "Z", "AB", "AH", "AJ", "AO", "AQ"), mw_cols=("J", "R", "AA", "AI", "AP"), dt_cols=("E", "AK"), dt_time_cols=("L", "T", "AC"), opt_cols=("A",), end_r=v_end_ref)
    add_validations_to_sheet(ws_lab, tp_cols=("D",), dt_cols=("E",), time_cols=("F", "G", "L"), qty_cols=("H", "M", "R"), opt_cols=("B",), end_r=l_end_ref)
    add_validations_to_sheet(ws_cft, yn_cols=("F", "G"), dt_cols=("D",), opt_cols=("A",), end_r=c_end_ref)

    # --------------------------------------------------------------------------
    # STEP 8: LIVE CRYOBOX VISUAL MAP (LINKED TO LAB_SAMPLES VIA CRYOBOX_LIVE_CALC)
    # --------------------------------------------------------------------------
    ws_live.append([
        "OPT_Label",
        "P_Loc", "P_Pfx", "P_Start", "P_End",
        "S_Loc", "S_Pfx", "S_Start", "S_End",
        "R_Loc", "R_Pfx", "R_Start", "R_End",
        "R_Seq49",
    ])

    def build_slot_formulas(loc_cell):
        sp = f'TRIM(LEFT(SUBSTITUTE({loc_cell},"-",REPT(" ",30)),30))'
        ep = f'TRIM(MID({loc_cell},FIND("-",{loc_cell})+1,30))'

        def parse_full(part):
            d1 = f'FIND(".",{part})'
            d2 = f'FIND(".",{part},{d1}+1)'
            bx = f'VALUE(MID({part},{d1}+1,{d2}-{d1}-1))'
            coord = f'MID({part},{d2}+1,5)'
            return f'(({bx}-1)*100+(CODE(LEFT({coord},1))-65)*10+VALUE(MID({coord},2,2)))'

        start_f = f'=IF({loc_cell}="",0,IFERROR({parse_full(sp)},0))'
        end_short = f'((INT((%START%-1)/100))*100+(CODE(LEFT({ep},1))-65)*10+VALUE(MID({ep},2,2)))'
        raw_end = f'IF(ISNUMBER(FIND(".",{ep})),{parse_full(ep)},{end_short})'
        end_f_template = f'=IF(OR({loc_cell}="",%START%=0),0,IF(NOT(ISNUMBER(FIND("-",{loc_cell}))),%START%,IFERROR(IF(OR({raw_end}<%START%,({raw_end}-%START%)>25),%START%,{raw_end}),%START%)))'
        return start_f, end_f_template

    for r in range(2, l_end_ref + 1):
        p_st, p_en_t = build_slot_formulas(f"B{r}")
        s_st, s_en_t = build_slot_formulas(f"F{r}")
        r_st, r_en_t = build_slot_formulas(f"J{r}")
        ws_live.append([
            f'=IF(Lab_Samples!B{r}="","",Lab_Samples!B{r}&IF(Lab_Samples!D{r}<>""," (T"&Lab_Samples!D{r}&")",""))',
            f'=UPPER(TRIM(IF(Lab_Samples!J{r}<>"",Lab_Samples!J{r},Lab_Samples!K{r})))',
            f'=IF(B{r}="","",LEFT(B{r},1))',
            p_st,
            p_en_t.replace("%START%", f"D{r}"),
            f'=UPPER(TRIM(IF(Lab_Samples!O{r}<>"",Lab_Samples!O{r},Lab_Samples!P{r})))',
            f'=IF(F{r}="","",LEFT(F{r},1))',
            s_st,
            s_en_t.replace("%START%", f"H{r}"),
            f'=UPPER(TRIM(IF(Lab_Samples!S{r}<>"",Lab_Samples!S{r},Lab_Samples!T{r})))',
            f'=IF(J{r}="","",LEFT(J{r},1))',
            r_st,
            r_en_t.replace("%START%", f"L{r}"),
            f'=IF(M{r}=0,0,INT((M{r}-1)/100)*49+INT(MOD(M{r}-1,100)/10)*7+MOD(M{r}-1,10)+1)',
        ])

    boxes = {}
    for opt_id, tp, loc_str, src_r, col_let_loc, live_col in box_entries:
        coords = expand_box_range(loc_str)
        if not coords:
            audit_log.append((
                "Lab_Samples", src_r, "", opt_id, col_let_loc, loc_str, "Unparseable box coordinate", "Skipped from Visual Map",
                f'=IF(Cryobox_Live_Calc!{live_col}{src_r}>0,"SOLVED","ACTION NEEDED")',
                f"1. Open Lab_Samples row {src_r} Col {col_let_loc}. 2. Fix typo into X.NNN.RC format (e.g. P.008.I8 - P.008.J1).",
            ))
            continue
        for box_id, r_let, c_num in coords:
            boxes.setdefault(box_id, {})
            key = (r_let, c_num)
            label = f"{opt_id} (T{tp})" if tp else opt_id
            if key in boxes[box_id]:
                prev = boxes[box_id][key]
                gslot = (int(box_id.split(".")[1]) - 1) * 100 + (ord(r_let) - 65) * 10 + c_num
                pfx = box_id[0]
                cnt_slot = (
                    f'COUNTIFS(Cryobox_Live_Calc!$C$2:$C${l_end_ref},"{pfx}",Cryobox_Live_Calc!$D$2:$D${l_end_ref},"<={gslot}",Cryobox_Live_Calc!$E$2:$E${l_end_ref},">={gslot}")+'
                    f'COUNTIFS(Cryobox_Live_Calc!$G$2:$G${l_end_ref},"{pfx}",Cryobox_Live_Calc!$H$2:$H${l_end_ref},"<={gslot}",Cryobox_Live_Calc!$I$2:$I${l_end_ref},">={gslot}")+'
                    f'COUNTIFS(Cryobox_Live_Calc!$K$2:$K${l_end_ref},"{pfx}",Cryobox_Live_Calc!$L$2:$L${l_end_ref},"<={gslot}",Cryobox_Live_Calc!$M$2:$M${l_end_ref},">={gslot}")'
                )
                audit_log.append((
                    "Lab_Samples", src_r, "", opt_id, col_let_loc, loc_str, f"Box collision at {box_id}.{r_let}{c_num}", f"Overlaps {prev}",
                    f'=IF(({cnt_slot})<=1,"SOLVED","ACTION NEEDED")',
                    f"1. Check freezer box {box_id} well {r_let}{c_num} ({opt_id} vs {prev}). 2. Move the misplaced sample's Location in Lab_Samples row {src_r} Col {col_let_loc}.",
                ))
            else:
                boxes[box_id][key] = label

    seed_boxes = {f"P.{i:03d}" for i in range(1, 26)} | {f"S.{i:03d}" for i in range(1, 26)} | {f"R.{i:03d}" for i in range(1, 16)}
    box_list = sorted(set(boxes.keys()) | seed_boxes)
    for i, b_id in enumerate(box_list, start=2):
        ws_lists.cell(i, 5, b_id)

    sorted_opts = sorted(all_opt_ids)
    for i, oid in enumerate(sorted_opts, start=2):
        ws_lists.cell(i, 6, oid)

    ws_lists["V1"] = "OPT_Num_Helper"
    for r_idx in range(3, p_end_ref + 1):
        ws_lists.cell(r_idx, 22, f'=IFERROR(VALUE(SUBSTITUTE(UPPER(TRIM(INDEX(Participants!$A:$A, ROW()))), "OPT-10-", "")), 0)')

    ws_lists.sheet_state = "hidden"
    ws_live.sheet_state = "hidden"

    ws_map["A1"] = "OPTIMA Interactive Cryobox Visual Map (Live-Linked to Lab_Samples)"
    ws_map.merge_cells("A1:K1")
    ws_map["A1"].font = Font(name="Calibri", size=16, bold=True, color=CLR_MAP)

    ws_map["A3"] = "Select Cryobox:"
    ws_map["A3"].font = BOLD_FONT
    ws_map["B3"] = sorted(boxes.keys())[0] if boxes else "P.001"
    ws_map["B3"].fill = YELLOW_FILL
    ws_map["B3"].font = Font(name="Calibri", size=12, bold=True, color="1F4E78")
    ws_map["B3"].border = INPUT_BORDER
    ws_map["B3"].protection = UNLOCKED

    dv_box = DataValidation(type="list", formula1=f"=Validation_Lists!$E$2:$E${len(box_list)+1}", allow_blank=False, showErrorMessage=True)
    ws_map.add_data_validation(dv_box)
    dv_box.add("B3")

    ws_map["D3"], ws_map["E3"] = "Slots Filled:", '=COUNTIF(B6:K15, "<>EMPTY") & " / " & IF(LEFT($B$3,1)="R", 49, 100)'
    ws_map["D3"].font, ws_map["E3"].font = BOLD_FONT, BOLD_FONT
    ws_map["G3"] = '=IF(COUNTIF(B6:K15, "*COLLISION*")>0, "ERR: Slot collision in this box!", "OK")'
    ws_map.merge_cells("G3:K3")
    add_status_cf(ws_map, "G3:K3", "G3")

    ws_map.cell(5, 1, "Row\\Col").fill = PatternFill("solid", fgColor=CLR_MAP)
    ws_map.cell(5, 1).font = HEADER_FONT
    for c_num in range(1, 11):
        cell = ws_map.cell(5, c_num + 1, c_num)
        cell.fill = PatternFill("solid", fgColor=CLR_MAP)
        cell.font = HEADER_FONT

    lc_pfx = "LEFT($B$3,1)"
    for r_idx in range(10):
        r_num = 6 + r_idx
        r_let = chr(65 + r_idx)
        hdr = ws_map.cell(r_num, 1, r_let)
        hdr.fill = SUBHEADER_FILL
        hdr.font = BOLD_FONT
        for c_num in range(1, 11):
            c_let = get_column_letter(c_num + 1)
            gslot = f"((VALUE(MID($B$3,3,3))-1)*100+(CODE($A{r_num})-65)*10+{c_let}$5)"
            cp = f'COUNTIFS(Cryobox_Live_Calc!$C$2:$C${l_end_ref},{lc_pfx},Cryobox_Live_Calc!$D$2:$D${l_end_ref},"<="&{gslot},Cryobox_Live_Calc!$E$2:$E${l_end_ref},">="&{gslot})'
            cs = f'COUNTIFS(Cryobox_Live_Calc!$G$2:$G${l_end_ref},{lc_pfx},Cryobox_Live_Calc!$H$2:$H${l_end_ref},"<="&{gslot},Cryobox_Live_Calc!$I$2:$I${l_end_ref},">="&{gslot})'
            cr_c = f'COUNTIFS(Cryobox_Live_Calc!$K$2:$K${l_end_ref},{lc_pfx},Cryobox_Live_Calc!$L$2:$L${l_end_ref},"<="&{gslot},Cryobox_Live_Calc!$M$2:$M${l_end_ref},">="&{gslot})'
            rp = f'SUMPRODUCT((Cryobox_Live_Calc!$C$2:$C${l_end_ref}={lc_pfx})*(Cryobox_Live_Calc!$D$2:$D${l_end_ref}<={gslot})*(Cryobox_Live_Calc!$E$2:$E${l_end_ref}>={gslot})*ROW(Cryobox_Live_Calc!$A$2:$A${l_end_ref}))'
            rs = f'SUMPRODUCT((Cryobox_Live_Calc!$G$2:$G${l_end_ref}={lc_pfx})*(Cryobox_Live_Calc!$H$2:$H${l_end_ref}<={gslot})*(Cryobox_Live_Calc!$I$2:$I${l_end_ref}>={gslot})*ROW(Cryobox_Live_Calc!$A$2:$A${l_end_ref}))'
            rr_f = f'SUMPRODUCT((Cryobox_Live_Calc!$K$2:$K${l_end_ref}={lc_pfx})*(Cryobox_Live_Calc!$L$2:$L${l_end_ref}<={gslot})*(Cryobox_Live_Calc!$M$2:$M${l_end_ref}>={gslot})*ROW(Cryobox_Live_Calc!$A$2:$A${l_end_ref}))'
            cell = ws_map.cell(r_num, c_num + 1)
            cell.value = (
                f'=IF($B$3="","",IF(({cp}+{cs}+{cr_c})=0,"EMPTY",'
                f'IF(({cp}+{cs}+{cr_c})>1,"COLLISION ("&({cp}+{cs}+{cr_c})&")",'
                f'INDEX(Cryobox_Live_Calc!$A$1:$A${l_end_ref},IF({cp}=1,{rp},IF({cs}=1,{rs},{rr_f}))))))'
            )
            cell.border = THIN_BORDER
        ws_map.row_dimensions[r_num].height = 24

    ws_map.conditional_formatting.add("B6:K15", CellIsRule(operator="equal", formula=['"EMPTY"'], fill=cf_fill("EDEDED"), font=Font(name="Calibri", size=9, color="808080")))
    ws_map.conditional_formatting.add("B6:K15", FormulaRule(formula=['ISNUMBER(SEARCH("COLLISION", B6))'], fill=RED_FILL_CF, font=RED_FONT))
    ws_map.conditional_formatting.add("B6:K15", FormulaRule(formula=['AND(B6<>"EMPTY", NOT(ISNUMBER(SEARCH("COLLISION", B6))))'], fill=cf_fill("F5EEF8"), font=Font(name="Calibri", size=9, bold=True, color=CLR_LAB)))

    ws_map["A18"] = "All Cryoboxes Inventory & Issue Monitor (P & S = 100 wells, R = 49 wells)"
    ws_map.merge_cells("A18:D18")
    ws_map["A18"].font = BOLD_FONT
    for c_i, h_txt in enumerate(["Box ID", "Slots Filled", "Availability", "Box Issues / Conflicts"], start=1):
        c_cell = ws_map.cell(19, c_i, h_txt)
        c_cell.fill = PatternFill("solid", fgColor=CLR_MAP)
        c_cell.font = HEADER_FONT

    inv_boxes = sorted(set(boxes.keys()) | {"P.001", "S.001", "R.001"})
    for pfx in ("P", "S", "R"):
        nums = [int(b.split(".")[1]) for b in inv_boxes if b.startswith(pfx + ".")]
        mx = max(nums) if nums else 1
        for k in range(mx + 1, mx + 4):
            inv_boxes.append(f"{pfx}.{k:03d}")
    inv_boxes = sorted(set(inv_boxes))

    box_end = max(20, 19 + len(inv_boxes))
    for i, b_id in enumerate(inv_boxes, start=20):
        bpfx = f"LEFT(A{i},1)"
        bmin = f"((VALUE(MID(A{i},3,3))-1)*100+1)"
        bmax = f"(VALUE(MID(A{i},3,3))*100)"
        sp_p = f'SUMPRODUCT((Cryobox_Live_Calc!$C$2:$C${l_end_ref}={bpfx})*(Cryobox_Live_Calc!$D$2:$D${l_end_ref}<={bmax})*(Cryobox_Live_Calc!$E$2:$E${l_end_ref}>={bmin})*((Cryobox_Live_Calc!$E$2:$E${l_end_ref}-Cryobox_Live_Calc!$D$2:$D${l_end_ref}+1)-(Cryobox_Live_Calc!$D$2:$D${l_end_ref}<{bmin})*({bmin}-Cryobox_Live_Calc!$D$2:$D${l_end_ref})-(Cryobox_Live_Calc!$E$2:$E${l_end_ref}>{bmax})*(Cryobox_Live_Calc!$E$2:$E${l_end_ref}-{bmax})))'
        sp_s = f'SUMPRODUCT((Cryobox_Live_Calc!$G$2:$G${l_end_ref}={bpfx})*(Cryobox_Live_Calc!$H$2:$H${l_end_ref}<={bmax})*(Cryobox_Live_Calc!$I$2:$I${l_end_ref}>={bmin})*((Cryobox_Live_Calc!$I$2:$I${l_end_ref}-Cryobox_Live_Calc!$H$2:$H${l_end_ref}+1)-(Cryobox_Live_Calc!$H$2:$H${l_end_ref}<{bmin})*({bmin}-Cryobox_Live_Calc!$H$2:$H${l_end_ref})-(Cryobox_Live_Calc!$I$2:$I${l_end_ref}>{bmax})*(Cryobox_Live_Calc!$I$2:$I${l_end_ref}-{bmax})))'
        sp_r = f'SUMPRODUCT((Cryobox_Live_Calc!$K$2:$K${l_end_ref}={bpfx})*(Cryobox_Live_Calc!$L$2:$L${l_end_ref}<={bmax})*(Cryobox_Live_Calc!$M$2:$M${l_end_ref}>={bmin})*((Cryobox_Live_Calc!$M$2:$M${l_end_ref}-Cryobox_Live_Calc!$L$2:$L${l_end_ref}+1)-(Cryobox_Live_Calc!$L$2:$L${l_end_ref}<{bmin})*({bmin}-Cryobox_Live_Calc!$L$2:$L${l_end_ref})-(Cryobox_Live_Calc!$M$2:$M${l_end_ref}>{bmax})*(Cryobox_Live_Calc!$M$2:$M${l_end_ref}-{bmax})))'
        cap = f'IF(LEFT(A{i},1)="R",49,100)'

        ws_map[f"A{i}"] = b_id
        ws_map[f"B{i}"] = f"={sp_p}+{sp_s}+{sp_r}"
        ws_map[f"C{i}"] = f'=IF(B{i}>={cap}, "FULL", IF(B{i}>=({cap}*0.9), "Almost Full (" & ({cap}-B{i}) & " left)", "Available (" & ({cap}-B{i}) & " left)"))'
        ws_map[f"D{i}"] = f'=IF(A{i}=$B$3, $G$3, IF(B{i}>{cap}, "ERR: Overfilled (>" & {cap} & " slots)!", IF(B{i}=0, "Empty", "Active (Select in B3 for QC)")))'
        for c_l in ("A", "B", "C", "D"):
            ws_map[f"{c_l}{i}"].border = THIN_BORDER

    if inv_boxes:
        ws_map.conditional_formatting.add(f"C20:C{box_end}", CellIsRule(operator="equal", formula=['"FULL"'], fill=RED_FILL_CF, font=RED_FONT))
        ws_map.conditional_formatting.add(f"C20:C{box_end}", FormulaRule(formula=['ISNUMBER(SEARCH("Almost Full", C20))'], fill=WARN_FILL_CF, font=WARN_FONT))
        ws_map.conditional_formatting.add(f"C20:C{box_end}", FormulaRule(formula=['ISNUMBER(SEARCH("Available", C20))'], fill=GREEN_FILL_CF, font=GREEN_FONT))
        add_status_cf(ws_map, f"D20:D{box_end}", "D20")
        ws_map.conditional_formatting.add(f"A20:B{box_end}", FormulaRule(formula=['ISNUMBER(SEARCH("ERR", $D20))'], fill=ROW_ERR_FILL, font=RED_FONT))

    ws_map.column_dimensions["A"].width = 16
    for c_num in range(2, 12):
        ws_map.column_dimensions[get_column_letter(c_num)].width = 16
    ws_map.column_dimensions["C"].width = 24
    ws_map.column_dimensions["D"].width = 28
    protect_ws(ws_map)

    # --------------------------------------------------------------------------
    # STEP 9: ACTIONABLE DATA QUALITY AUDIT (Cols A..J, Live Status + Step-by-Step)
    # --------------------------------------------------------------------------
    aud_headers = [
        "Target_Sheet", "Row", "Screening_No", "URN", "Column",
        "Original_Value", "Issue_Detected", "Action_Taken", "Audit_Status", "Step_By_Step_Fix",
    ]
    ws_aud.append(aud_headers)
    style_header_row(ws_aud, 1, len(aud_headers), CLR_AUD)
    for row in audit_log:
        ws_aud.append(list(row))

    aud_max = max(2, ws_aud.max_row)
    for rr in range(2, aud_max + 1):
        ws_aud[f"I{rr}"].protection = UNLOCKED
    ws_aud.auto_filter.ref = f"A1:J{aud_max}"
    ws_aud.freeze_panes = "A2"

    ws_aud.conditional_formatting.add(
        f"A2:J{aud_max}",
        FormulaRule(formula=['$I2="ACTION NEEDED"'], fill=AUDIT_ACT_FILL, font=Font(name="Calibri", size=11, bold=True, color="9C0006")),
    )
    ws_aud.conditional_formatting.add(
        f"A2:J{aud_max}",
        FormulaRule(formula=['ISNUMBER(SEARCH("SOLVED", $I2))'], fill=AUDIT_OK_FILL, font=Font(name="Calibri", size=11, color="006100")),
    )

    for idx, w in enumerate([15, 8, 13, 14, 9, 32, 36, 28, 20, 56], start=1):
        ws_aud.column_dimensions[get_column_letter(idx)].width = w
    protect_ws(ws_aud)

    # --------------------------------------------------------------------------
    # STEP 10: COLOR-CODED DASHBOARD + CLEAN, READABLE CHARTS
    # --------------------------------------------------------------------------
    ws_dash["A1"] = "OPTIMA Study - Color-Coded Executive Dashboard"
    ws_dash.merge_cells("A1:K1")
    ws_dash["A1"].font = Font(name="Calibri", size=16, bold=True, color=CLR_DASH)

    legend = [
        ("A2", "Blue = Participants", CLR_PART, None),
        ("B2", "Open ->", CLR_PART, "Participants"),
        ("D2", "Green = Clinical_Visits", CLR_VIS, None),
        ("E2", "Open ->", CLR_VIS, "Clinical_Visits"),
        ("G2", "Purple = Lab_Samples", CLR_LAB, None),
        ("H2", "Open ->", CLR_LAB, "Lab_Samples"),
        ("J2", "Orange = CFT_Tracking", CLR_CFT, None),
        ("K2", "Open ->", CLR_CFT, "CFT_Tracking"),
    ]
    for cell_ref, txt, clr, sh in legend:
        cell = ws_dash[cell_ref]
        cell.fill = PatternFill("solid", fgColor=clr)
        if sh:
            cell.value = f'=HYPERLINK("#\'{sh}\'!A1", "Open Sheet ->")'
            cell.font = LINK_FONT
        else:
            cell.value = txt
            cell.font = HEADER_FONT

    def render_card(col1, col2, start_row, title, sheet_name, hdr_hex, tint_fill, items):
        ws_dash[f"{col1}{start_row}"] = title
        ws_dash[f"{col1}{start_row}"].font = HEADER_FONT
        ws_dash[f"{col1}{start_row}"].fill = PatternFill("solid", fgColor=hdr_hex)
        ws_dash[f"{col2}{start_row}"] = f'=HYPERLINK("#\'{sheet_name}\'!A1", "{sheet_name} ->")'
        ws_dash[f"{col2}{start_row}"].font = LINK_FONT
        ws_dash[f"{col2}{start_row}"].fill = PatternFill("solid", fgColor=hdr_hex)

        ws_dash[f"{col1}{start_row+1}"], ws_dash[f"{col2}{start_row+1}"] = "Metric", "Count"
        for cl in (col1, col2):
            ws_dash[f"{cl}{start_row+1}"].fill = SUBHEADER_FILL
            ws_dash[f"{cl}{start_row+1}"].font = BOLD_FONT

        for i, (lbl, fml) in enumerate(items, start=start_row + 2):
            ws_dash[f"{col1}{i}"] = lbl
            ws_dash[f"{col2}{i}"] = fml
            ws_dash[f"{col1}{i}"].fill = tint_fill
            ws_dash[f"{col2}{i}"].fill = tint_fill
            ws_dash[f"{col1}{i}"].border = THIN_BORDER
            ws_dash[f"{col2}{i}"].border = THIN_BORDER
            ws_dash[f"{col2}{i}"].font = BOLD_FONT

    render_card("A", "B", 4, "1. Enrolment Pipeline", "Participants", CLR_PART, TINT_PART, [
        ("Total Screened (with URN)", f'=COUNTIF({rng("Participants","E",3,p_end_ref)}, "<>")'),
        ("Consented & Enrolled", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "Consented & Enrolled")'),
        ("Consented (Pending Enrol)", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "Consented (Pending Enrol)")'),
        ("Declined / Lost", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "Declined / Lost")'),
        ("Withdrawn", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "Withdrawn")'),
        ("Miscarried", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "Miscarried")'),
        ("Ineligible", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "Ineligible")'),
        ("No Capacity / Appts", f'=COUNTIF({rng("Participants","AH",3,p_end_ref)}, "No Capacity / Appts")'),
        ("OPT_IDs Linked (OPT-10-XXX)", f'=COUNTIF({rng("Participants","A",3,p_end_ref)}, "OPT-10-*")'),
        ("Data Alerts (WARN / ERR)", f'=COUNTIFS({rng("Participants","E",3,p_end_ref)}, "<>", {rng("Participants","AL",3,p_end_ref)}, "<>OK")'),
    ])

    render_card("A", "B", 17, "2. Eligibility & FIN Flags", "Participants", CLR_PART, TINT_PART, [
        ("English Speaking = Yes", f'=COUNTIF({rng("Participants","H",3,p_end_ref)}, "Yes")'),
        ("English Speaking = No", f'=COUNTIF({rng("Participants","H",3,p_end_ref)}, "No")'),
        ("Cardiac Disease = Yes", f'=COUNTIF({rng("Participants","I",3,p_end_ref)}, "Yes")'),
        ("Singleton = Yes", f'=COUNTIF({rng("Participants","J",3,p_end_ref)}, "Yes")'),
        ("Major Fetal Anomaly = Yes", f'=COUNTIF({rng("Participants","K",3,p_end_ref)}, "Yes")'),
        ("Target: Enrol at 20K", f'=COUNTIF({rng("Participants","AI",3,p_end_ref)}, "Enrol at 20K")'),
        ("Target: Enrol at 36K", f'=COUNTIF({rng("Participants","AI",3,p_end_ref)}, "Enrol at 36K")'),
        ("FIN: Verbal Consent", f'=COUNTIF({rng("Participants","AJ",3,p_end_ref)}, "*Verbal*")'),
        ("FIN: Unsuccessful Bloods", f'=COUNTIF({rng("Participants","AJ",3,p_end_ref)}, "*Unsuccessful*")'),
        ("FIN: No 36K / Growth Spot", f'=COUNTIF({rng("Participants","AJ",3,p_end_ref)}, "*No 36K*")'),
        ("FIN: Butterfly Needle Only", f'=COUNTIF({rng("Participants","AJ",3,p_end_ref)}, "*Butterfly*")'),
        ("FIN: FTA Noted", f'=COUNTIF({rng("Participants","AJ",3,p_end_ref)}, "*FTA*")'),
    ])

    render_card("D", "E", 4, "3. Consent & Documentation", "Participants", CLR_PART, TINT_PART, [
        ("PI Given = Yes", f'=COUNTIF({rng("Participants","R",3,p_end_ref)}, "Yes")'),
        ("Phone Call Consent = Yes", f'=COUNTIF({rng("Participants","S",3,p_end_ref)}, "Yes")'),
        ("Consent Signed = Yes", f'=COUNTIF({rng("Participants","T",3,p_end_ref)}, "Yes")'),
        ("Consent Signed = Verbal", f'=COUNTIF({rng("Participants","T",3,p_end_ref)}, "Verbal")'),
        ("Future Studies = Yes", f'=COUNTIF({rng("Participants","V",3,p_end_ref)}, "Yes")'),
        ("Referral Made = Yes", f'=COUNTIF({rng("Participants","W",3,p_end_ref)}, "Yes")'),
        ("Documented in ieMR = Yes", f'=COUNTIF({rng("Participants","X",3,p_end_ref)}, "Yes")'),
    ])

    render_card("D", "E", 15, "4. Midwife Screening Volume", "Participants", CLR_PART, TINT_PART, [
        ("Jen", f'=COUNTIF({rng("Participants","Y",3,p_end_ref)}, "Jen")'),
        ("Amy", f'=COUNTIF({rng("Participants","Y",3,p_end_ref)}, "Amy")'),
        ("Maryann", f'=COUNTIF({rng("Participants","Y",3,p_end_ref)}, "Maryann")'),
        ("Shelley", f'=COUNTIF({rng("Participants","Y",3,p_end_ref)}, "Shelley")'),
        ("Gina", f'=COUNTIF({rng("Participants","Y",3,p_end_ref)}, "Gina")'),
        ("Bec", f'=COUNTIF({rng("Participants","Y",3,p_end_ref)}, "Bec")'),
    ])

    render_card("G", "H", 4, "5. Longitudinal Visits", "Clinical_Visits", CLR_VIS, TINT_VIS, [
        ("Enrolled in Visits", f'=COUNTIF({rng("Clinical_Visits","A",2,v_end_ref)}, "OPT-10-*")'),
        ("Enrolment Appt", f'=COUNTIF({rng("Clinical_Visits","E",2,v_end_ref)}, ">0")'),
        ("Visit 1 (11-14w)", f'=COUNTIF({rng("Clinical_Visits","L",2,v_end_ref)}, ">0")'),
        ("Visit 2 (20-22w)", f'=COUNTIF({rng("Clinical_Visits","T",2,v_end_ref)}, ">0")'),
        ("Visit 3 (35-37w)", f'=COUNTIF({rng("Clinical_Visits","AC",2,v_end_ref)}, ">0")'),
        ("Deliveries Recorded", f'=COUNTIF({rng("Clinical_Visits","AK",2,v_end_ref)}, ">0")'),
        ("V1 REDCap = Yes", f'=COUNTIF({rng("Clinical_Visits","S",2,v_end_ref)}, "Yes")'),
        ("V2 REDCap = Yes", f'=COUNTIF({rng("Clinical_Visits","AB",2,v_end_ref)}, "Yes")'),
        ("V3 REDCap = Yes", f'=COUNTIF({rng("Clinical_Visits","AJ",2,v_end_ref)}, "Yes")'),
    ])

    render_card("G", "H", 16, "6. Wet Lab & Centrifuge QC", "Lab_Samples", CLR_LAB, TINT_LAB, [
        ("Sample Visits Logged", f'=COUNTIF({rng("Lab_Samples","B",2,l_end_ref)}, "OPT-10-*")'),
        ("Plasma Aliquots", f'=SUM({rng("Lab_Samples","H",2,l_end_ref)})'),
        ("Serum Aliquots", f'=SUM({rng("Lab_Samples","M",2,l_end_ref)})'),
        ("RNA Tubes", f'=SUM({rng("Lab_Samples","R",2,l_end_ref)})'),
        ("Centrifuge OK", f'=COUNTIF({rng("Lab_Samples","V",2,l_end_ref)}, "OK")'),
        ("Centrifuge Alerts (WARN/ERR)", f'=COUNTIFS({rng("Lab_Samples","V",2,l_end_ref)}, "<>OK", {rng("Lab_Samples","V",2,l_end_ref)}, "<>")'),
    ])

    render_card("J", "K", 4, "7. CFTs & Path Qld", "CFT_Tracking", CLR_CFT, TINT_CFT, [
        ("Consents to CFTs = Yes", f'=COUNTIF({rng("Participants","AB",3,p_end_ref)}, "Yes")'),
        ("Consents to CFTs = No", f'=COUNTIF({rng("Participants","AB",3,p_end_ref)}, "No")'),
        ("Total in CFT_Tracking", f'=COUNTIF({rng("CFT_Tracking","A",2,c_end_ref)}, "OPT-10-*")'),
        ("Requests Sent = Yes", f'=COUNTIF({rng("CFT_Tracking","F",2,c_end_ref)}, "Yes")'),
        ("CFTs Retrieved = Yes", f'=COUNTIF({rng("CFT_Tracking","G",2,c_end_ref)}, "Yes")'),
        ("Pending Retrieval", f'=COUNTIFS({rng("CFT_Tracking","F",2,c_end_ref)}, "Yes", {rng("CFT_Tracking","G",2,c_end_ref)}, "<>Yes")'),
        ("Date Sync Warnings", f'=COUNTIF({rng("CFT_Tracking","H",2,c_end_ref)}, "WARN*")'),
    ])

    def clean_bar_chart(chart_type, title, min_col, min_row, max_row, cat_col):
        ch = BarChart()
        ch.type = chart_type
        ch.style = 2
        ch.title = title
        ch.legend = None
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.x_axis.tickLblPos = "low"
        ch.y_axis.tickLblPos = "low"
        ch.add_data(Reference(ws_dash, min_col=min_col, min_row=min_row, max_row=max_row))
        ch.set_categories(Reference(ws_dash, min_col=cat_col, min_row=min_row, max_row=max_row))
        ch.dataLabels = DataLabelList(showVal=True, showSerName=False, showCatName=False, showLegendKey=False, showPercent=False)
        ch.width, ch.height = 20, 11
        return ch

    ws_dash.add_chart(clean_bar_chart("col", "Screening & Enrolment Outcomes", 2, 7, 13, 1), "A32")
    ws_dash.add_chart(clean_bar_chart("col", "Longitudinal Visit Progression", 8, 6, 11, 7), "G32")
    ws_dash.add_chart(clean_bar_chart("bar", "Midwife Screening Volume", 5, 17, 22, 4), "A55")

    ch4 = PieChart()
    ch4.style = 2
    ch4.title = "Wet Lab Aliquots Collected"
    ch4.legend.position = "r"
    ch4.add_data(Reference(ws_dash, min_col=8, min_row=19, max_row=21))
    ch4.set_categories(Reference(ws_dash, min_col=7, min_row=19, max_row=21))
    ch4.dataLabels = DataLabelList(showVal=True, showPercent=True, showSerName=False, showCatName=False, showLegendKey=False)
    ch4.width, ch4.height = 20, 11
    ws_dash.add_chart(ch4, "G55")

    for col_l, w in (("A", 30), ("B", 15), ("C", 3), ("D", 30), ("E", 15), ("F", 3), ("G", 30), ("H", 15), ("I", 3), ("J", 28), ("K", 16)):
        ws_dash.column_dimensions[col_l].width = w
    protect_ws(ws_dash)

    # --------------------------------------------------------------------------
    # STEP 11: MASTER_ENTRY COLOR-CODED SINGLE-ENTRY HUB
    # --------------------------------------------------------------------------
    ws_master["A1"] = "OPTIMA Midwife Master Excel Database"
    ws_master.merge_cells("A1:F1")
    ws_master["A1"].font = Font(name="Calibri", size=16, bold=True, color=CLR_MST)
    ws_master["A2"] = "Select OPT ID (C3) OR clear C3 first to search by URN / Last Name (C4). If multiple share a Last Name, enter URN instead."
    ws_master.merge_cells("A2:F2")
    ws_master["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    ws_master["B3"], ws_master["C3"] = "Select OPT ID:", "OPT-10-001"
    ws_master["D3"], ws_master["E3"] = "Filter Source Sheet:", "All"
    ws_master["B4"], ws_master["C4"] = "OR Type URN / Last Name (Clear C3 first):", ""
    ws_master["D4"] = (
        f'=IF(AND(C3<>"",C4<>""), "WARN: Clear C3 to search by URN/Name!", '
        f'IF(AND(C3="",C4<>"",NOT(ISNUMBER(C4)),COUNTIF({rng("Participants","C",3,p_end_ref)},C4)>1), '
        f'"WARN: "&COUNTIF({rng("Participants","C",3,p_end_ref)},C4)&" share this Last Name (showing 1st) - enter URN!", ""))'
    )
    ws_master.merge_cells("D4:F4")
    ws_master.conditional_formatting.add("D4:F4", FormulaRule(formula=['D4<>""'], fill=WARN_FILL_CF, font=WARN_FONT))

    lk_opt_e = f'_xlfn.XLOOKUP(C4, {rng("Participants","E",3,p_end_ref)}, {rng("Participants","A",3,p_end_ref)})'
    lk_opt_c = f'_xlfn.XLOOKUP(C4, {rng("Participants","C",3,p_end_ref)}, {rng("Participants","A",3,p_end_ref)})'
    lk_urn_a = f'_xlfn.XLOOKUP(C5, {rng("Participants","A",3,p_end_ref)}, {rng("Participants","E",3,p_end_ref)})'
    lk_urn_c = f'_xlfn.XLOOKUP(C4, {rng("Participants","C",3,p_end_ref)}, {rng("Participants","E",3,p_end_ref)})'

    ws_master["B5"], ws_master["C5"] = "Active OPT_ID:", (
        f'=IF(C3<>"", C3, IF(C4="", "", '
        f'IF(ISNUMBER(C4), IFERROR(IF({lk_opt_e}="", "", {lk_opt_e}), ""), '
        f'IFERROR(IF({lk_opt_c}="", "", {lk_opt_c}), ""))))'
    )
    ws_master["D5"], ws_master["E5"] = "Active URN:", (
        f'=IF(C5<>"", IFERROR(IF({lk_urn_a}="", "", {lk_urn_a}), IF(ISNUMBER(C4), C4, "")), '
        f'IF(C4="", "", IF(ISNUMBER(C4), C4, IFERROR(IF({lk_urn_c}="", "", {lk_urn_c}), ""))))'
    )
    ws_master["B6"], ws_master["C6"] = "Lab Visit Timepoint (1, 2, or 3):", 1

    ws_master["A7"] = "Dates: DD-MM-YYYY | Date/Time: DD-MM-YYYY HH:MM (24hr). Type CLEAR in Col E to blank a field. To ADD new person, clear C3 & C4."
    ws_master.merge_cells("A7:F7")
    ws_master["A7"].font = Font(name="Calibri", size=10, bold=True, color="9C6500")
    ws_master["A7"].fill = YELLOW_FILL

    for c_ref in ("C3", "E3", "C4", "C6"):
        ws_master[c_ref].fill = YELLOW_FILL
        ws_master[c_ref].border = INPUT_BORDER
        ws_master[c_ref].font = BOLD_FONT
        ws_master[c_ref].protection = UNLOCKED
    for c_ref in ("B3", "D3", "B4", "B5", "D5", "B6"):
        ws_master[c_ref].font = BOLD_FONT
    for c_ref in ("C5", "E5"):
        ws_master[c_ref].fill = FORMULA_FILL
        ws_master[c_ref].font = BOLD_FONT
        ws_master[c_ref].border = THIN_BORDER

    dv_opt = DataValidation(type="list", formula1=f"=Validation_Lists!$F$2:$F${max(len(sorted_opts) + 1, 2)}", allow_blank=True, showErrorMessage=True)
    dv_opt.errorStyle = "warning"
    dv_opt.errorTitle = "New or Unlisted OPT ID"
    dv_opt.error = "Proceed if entering a new OPT ID."
    dv_flt = DataValidation(type="list", formula1="=Validation_Lists!$J$2:$J$7", allow_blank=False, showErrorMessage=True)
    dv_tp = DataValidation(type="list", formula1="=Validation_Lists!$D$2:$D$4", allow_blank=False, showErrorMessage=True)
    ws_master.add_data_validation(dv_opt)
    ws_master.add_data_validation(dv_flt)
    ws_master.add_data_validation(dv_tp)
    dv_opt.add("C3")
    dv_flt.add("E3")
    dv_tp.add("C6")

    m_headers = ["Section", "Field Name", "Source Sheet (Color Key)", "Current Saved Value", "Enter New / Updated Value Here", "Save Status / Error"]
    for c_i, h in enumerate(m_headers, start=1):
        cell = ws_master.cell(8, c_i, h)
        cell.fill = PatternFill("solid", fgColor=CLR_MST)
        cell.font = HEADER_FONT

    def part_lk(col_l):
        lk_a = f'_xlfn.XLOOKUP($C$5, {rng("Participants","A",3,p_end_ref)}, {rng("Participants",col_l,3,p_end_ref)})'
        lk_e = f'_xlfn.XLOOKUP($E$5, {rng("Participants","E",3,p_end_ref)}, {rng("Participants",col_l,3,p_end_ref)})'
        lk_c = f'_xlfn.XLOOKUP($C$4, {rng("Participants","C",3,p_end_ref)}, {rng("Participants",col_l,3,p_end_ref)})'
        if col_l == "A":
            lk_a = f'IF({lk_a}="", "", {lk_a})'
            lk_e = f'IF({lk_e}="", "", {lk_e})'
            lk_c = f'IF({lk_c}="", "", {lk_c})'
        return (
            f'=IF(AND($C$5="", $E$5="", $C$4=""), "", '
            f'IF($C$5<>"", IFERROR({lk_a}, ""), '
            f'IF(AND($E$5<>"", $E$5<>"MISSING_CHECK"), IFERROR({lk_e}, IF($C$4<>"", IFERROR({lk_c}, ""), "")), '
            f'IF($C$4<>"", IFERROR({lk_c}, ""), ""))))'
        )

    def vis_lk(col_l):
        return f'=IF($C$5="", "", IFERROR(_xlfn.XLOOKUP($C$5, {rng("Clinical_Visits","A",2,v_end_ref)}, {rng("Clinical_Visits",col_l,2,v_end_ref)}), ""))'

    def lab_lk(col_l):
        return f'=IF($C$5="", "", IFERROR(_xlfn.XLOOKUP($C$5&"_T"&$C$6, {rng("Lab_Samples","A",2,l_end_ref)}, {rng("Lab_Samples",col_l,2,l_end_ref)}), ""))'

    def lab_loc_lk(man_col, auto_col):
        man_x = f'_xlfn.XLOOKUP($C$5&"_T"&$C$6, {rng("Lab_Samples","A",2,l_end_ref)}, {rng("Lab_Samples",man_col,2,l_end_ref)}, "")'
        aut_x = f'_xlfn.XLOOKUP($C$5&"_T"&$C$6, {rng("Lab_Samples","A",2,l_end_ref)}, {rng("Lab_Samples",auto_col,2,l_end_ref)}, "")'
        return f'=IF($C$5="", "", IFERROR(IF(ISTEXT({man_x}), {man_x}, {aut_x}), ""))'

    def cft_lk(col_l):
        return f'=IF($C$5="", "", IFERROR(_xlfn.XLOOKUP($C$5, {rng("CFT_Tracking","A",2,c_end_ref)}, {rng("CFT_Tracking",col_l,2,c_end_ref)}), ""))'

    sheet_colors = {
        "Participants": CLR_PART,
        "Clinical_Visits": CLR_VIS,
        "Lab_Samples": CLR_LAB,
        "CFT_Tracking": CLR_CFT,
        "Auto-Calculated": "595959",
    }

    opt_label_fml = (
        f'=IF(AND(D9<>"", D9<>0), "OPT Number", '
        f'"Recommended OPT Number: OPT-10-" & TEXT(MAX(Validation_Lists!$V$3:$V${p_end_ref}) + 1, "000"))'
    )

    lab_sec_fml = '="Lab (Timepoint "&$C$6&")"'
    m_fields = [
        ("Demographics", opt_label_fml, "Participants", part_lk("A"), None, "opt"),
        ("Demographics", "Last Name", "Participants", part_lk("C"), None, None),
        ("Demographics", "First Name", "Participants", part_lk("D"), None, None),
        ("Demographics", "URN", "Participants", part_lk("E"), "0", None),
        ("Demographics", "Date of Birth", "Participants", part_lk("F"), "dd-mm-yyyy", "date"),
        ("Demographics", "Age (Auto)", "Auto-Calculated", part_lk("G"), "0", "locked"),
        ("Demographics", "English Speaking", "Participants", part_lk("H"), None, "yn"),
        ("Demographics", "Maternal Cardiac Disease", "Participants", part_lk("I"), None, "yn"),
        ("Demographics", "Singleton", "Participants", part_lk("J"), None, "yn"),
        ("Demographics", "EDC", "Participants", part_lk("M"), "dd-mm-yyyy", "date"),
        ("Screening", "Screening Date", "Participants", part_lk("P"), "dd-mm-yyyy", "date"),
        ("Screening", "Screen Gest (Auto W.D)", "Auto-Calculated", part_lk("Q"), "0.0", "locked"),
        ("Screening", "FIN / Notes", "Participants", part_lk("N"), None, None),
        ("Screening", "PI Given", "Participants", part_lk("R"), None, "yn"),
        ("Screening", "Phone Call Consent", "Participants", part_lk("S"), None, "yn"),
        ("Screening", "Consent Form Signed", "Participants", part_lk("T"), None, "consent"),
        ("Screening", "Referral Made", "Participants", part_lk("W"), None, "yn"),
        ("Screening", "Document in ieMR", "Participants", part_lk("X"), None, "yn"),
        ("Screening", "Midwife @ Screening", "Participants", part_lk("Y"), None, "midwife"),
        ("Screening", "Enrolment Status (Auto)", "Auto-Calculated", part_lk("AH"), None, "locked"),
        ("Screening", "Validation Flag (Auto)", "Auto-Calculated", part_lk("AL"), None, "locked"),
        ("Clinical Visits", "Enrolment Appt Date", "Clinical_Visits", vis_lk("E"), "dd-mm-yyyy", "date"),
        ("Clinical Visits", "USS", "Clinical_Visits", vis_lk("H"), None, None),
        ("Clinical Visits", "Visit 1 (11-14w) Date/Time", "Clinical_Visits", vis_lk("L"), "dd-mm-yyyy hh:mm", "dt_time"),
        ("Clinical Visits", "Visit 1 Gest (Auto W.D)", "Auto-Calculated", vis_lk("M"), "0.0", "locked"),
        ("Clinical Visits", "Visit 2 (20-22w) Date/Time", "Clinical_Visits", vis_lk("T"), "dd-mm-yyyy hh:mm", "dt_time"),
        ("Clinical Visits", "Visit 2 Gest (Auto W.D)", "Auto-Calculated", vis_lk("U"), "0.0", "locked"),
        ("Clinical Visits", "Visit 2 BP", "Clinical_Visits", vis_lk("V"), None, None),
        ("Clinical Visits", "Visit 3 (35-37w) Date/Time", "Clinical_Visits", vis_lk("AC"), "dd-mm-yyyy hh:mm", "dt_time"),
        ("Clinical Visits", "Visit 3 Gest (Auto W.D)", "Auto-Calculated", vis_lk("AD"), "0.0", "locked"),
        ("Clinical Visits", "Delivery Date", "Clinical_Visits", vis_lk("AK"), "dd-mm-yyyy", "date"),
        ("Clinical Visits", "Mode of Delivery", "Clinical_Visits", vis_lk("AM"), None, None),
        (lab_sec_fml, "Sample Date", "Lab_Samples", lab_lk("E"), "dd-mm-yyyy", "date"),
        (lab_sec_fml, "Blood Collection Time", "Lab_Samples", lab_lk("F"), "hh:mm", "time"),
        (lab_sec_fml, "Plasma Centrifuge Start", "Lab_Samples", lab_lk("G"), "hh:mm", "time"),
        (lab_sec_fml, "Plasma Aliquots", "Lab_Samples", lab_lk("H"), "0", "qty"),
        (lab_sec_fml, "Plasma Location (Auto)", "Auto-Calculated", lab_loc_lk("J", "K"), None, "locked"),
        (lab_sec_fml, "Serum Centrifuge Start", "Lab_Samples", lab_lk("L"), "hh:mm", "time"),
        (lab_sec_fml, "Serum Aliquots", "Lab_Samples", lab_lk("M"), "0", "qty"),
        (lab_sec_fml, "Serum Location (Auto)", "Auto-Calculated", lab_loc_lk("O", "P"), None, "locked"),
        (lab_sec_fml, "RNA Tubes (Qty)", "Lab_Samples", lab_lk("R"), "0", "qty"),
        (lab_sec_fml, "RNA Location (Auto)", "Auto-Calculated", lab_loc_lk("S", "T"), None, "locked"),
        (lab_sec_fml, "Centrifuge Time Check (Auto)", "Auto-Calculated", lab_lk("V"), None, "locked"),
        ("CFTs", "Consents to CFTs (Y/N)", "Participants", part_lk("AB"), None, "yn"),
        ("CFTs", "Date of CFTs @ QH", "CFT_Tracking", cft_lk("D"), "dd-mm-yyyy", "date"),
        ("CFTs", "Request Sent to Path Qld", "CFT_Tracking", cft_lk("F"), None, "yn"),
        ("CFTs", "CFTs Retrieved by Path Qld", "CFT_Tracking", cft_lk("G"), None, "yn"),
        ("Withdrawal", "Withdrawal Date", "Participants", part_lk("AC"), "dd-mm-yyyy", "date"),
        ("Withdrawal", "Withdrawal Reason", "Participants", part_lk("AE"), None, None),
        ("Withdrawal", "Withdrawal Signed/Scanned", "Participants", part_lk("AF"), None, None),
        ("Withdrawal", "Withdrawal Midwife", "Participants", part_lk("AG"), None, "midwife"),
    ]

    dv_m_yn  = DataValidation(type="list", formula1="=Validation_Lists!$G$2:$G$4", allow_blank=True, showErrorMessage=True)
    dv_m_con = DataValidation(type="list", formula1="=Validation_Lists!$H$2:$H$5", allow_blank=True, showErrorMessage=True)
    dv_m_mw  = DataValidation(type="list", formula1="=Validation_Lists!$I$2:$I$8", allow_blank=True, showErrorMessage=True)
    dv_m_opt = DataValidation(type="custom", formula1='=OR(E9="",UPPER(E9)="CLEAR",LEFT(E9,7)="OPT-10-")', allow_blank=True, showErrorMessage=True)
    dv_m_opt.errorStyle = "warning"
    dv_m_opt.errorTitle, dv_m_opt.error = "OPT ID Format", "Use format OPT-10-001 (or CLEAR)."
    for dv in (dv_m_yn, dv_m_con, dv_m_mw, dv_m_opt):
        ws_master.add_data_validation(dv)

    for idx, (sec, fname, sh_lbl, fml, n_fmt, v_type) in enumerate(m_fields, start=9):
        ws_master.cell(idx, 1, sec).font = BOLD_FONT
        ws_master.cell(idx, 2, fname).font = REG_FONT

        sh_cell = ws_master.cell(idx, 3, sh_lbl)
        sh_cell.fill = PatternFill("solid", fgColor=sheet_colors.get(sh_lbl, "595959"))
        sh_cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

        cur = ws_master.cell(idx, 4, fml)
        cur.fill = FORMULA_FILL
        cur.font = REG_FONT
        if n_fmt in ("dd-mm-yyyy", "dd-mm-yyyy hh:mm", "hh:mm"):
            cur.number_format = f"{n_fmt};;"
        elif n_fmt:
            cur.number_format = n_fmt
        else:
            cur.number_format = "General;;"

        inp = ws_master.cell(idx, 5, "")
        if v_type == "locked":
            inp.value = "(Auto-calculated)"
            inp.fill = MUTED_FILL
            inp.font = Font(name="Calibri", size=10, italic=True, color="808080")
        else:
            inp.fill = INPUT_FILL
            inp.border = INPUT_BORDER
            inp.protection = UNLOCKED
            if n_fmt in ("dd-mm-yyyy", "dd-mm-yyyy hh:mm", "hh:mm"):
                inp.number_format = f"{n_fmt};;"
            elif n_fmt:
                inp.number_format = n_fmt
            if v_type == "opt":
                dv_m_opt.add(f"E{idx}")
            elif v_type == "yn":
                dv_m_yn.add(f"E{idx}")
            elif v_type == "consent":
                dv_m_con.add(f"E{idx}")
            elif v_type == "midwife":
                dv_m_mw.add(f"E{idx}")
            elif v_type == "date":
                dv_dt_row = make_date_dv(f"E{idx}", include_time=False, allow_clear=True)
                ws_master.add_data_validation(dv_dt_row)
                dv_dt_row.add(f"E{idx}")
            elif v_type == "dt_time":
                dv_dt_row = make_date_dv(f"E{idx}", include_time=True, allow_clear=True)
                ws_master.add_data_validation(dv_dt_row)
                dv_dt_row.add(f"E{idx}")
            elif v_type == "time":
                dv_tm = DataValidation(type="custom", formula1=f'=OR(LOWER(E{idx})="clear",AND(ISNUMBER(E{idx}),E{idx}>=0,E{idx}<1))', allow_blank=True, showErrorMessage=True, showInputMessage=True)
                dv_tm.errorTitle, dv_tm.error = "Invalid Time", "Enter 24hr HH:MM (e.g. 14:30) or CLEAR."
                dv_tm.promptTitle, dv_tm.prompt = "Format: HH:MM (24hr)", "Enter 24hr time as HH:MM (e.g. 14:30) or CLEAR."
                ws_master.add_data_validation(dv_tm)
                dv_tm.add(f"E{idx}")
            elif v_type == "qty":
                dv_qt = DataValidation(type="custom", formula1=f'=IF(UPPER(E{idx})="CLEAR",1,AND(ISNUMBER(E{idx}),INT(E{idx})=E{idx},E{idx}>=0,E{idx}<=20))', allow_blank=True, showErrorMessage=True)
                dv_qt.errorTitle, dv_qt.error = "Invalid Count", "Enter whole number 0-20 or CLEAR."
                ws_master.add_data_validation(dv_qt)
                dv_qt.add(f"E{idx}")

        ws_master.cell(idx, 6, "")
        for c_i in range(1, 7):
            ws_master.cell(idx, c_i).border = THIN_BORDER

    m_end = 8 + len(m_fields)  # Row 59
    add_status_cf(ws_master, "D29:D29", "D29")
    add_status_cf(ws_master, "D51:D51", "D51")
    add_status_cf(ws_master, f"F9:F{m_end}", "F9")

    for col_l, w in (("A", 24), ("B", 30), ("C", 22), ("D", 36), ("E", 36), ("F", 34)):
        ws_master.column_dimensions[col_l].width = w
    ws_master.auto_filter.ref = f"A8:F{m_end}"
    ws_master.freeze_panes = "A9"
    protect_ws(ws_master)

    # --------------------------------------------------------------------------
    # STEP 12: DELIBERATELY CENTER EVERY CELL ACROSS THE WORKBOOK
    # --------------------------------------------------------------------------
    for ws in wb_out.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = CENTER_ALIGN

    out_buffer = BytesIO()
    wb_out.save(out_buffer)
    out_buffer.seek(0)

    summary = {
        "participants": max(p_max - 2, 0),
        "visits": len(act_rows),
        "lab_samples": max(lr - 2, 0),
        "cft_rows": max(cr - 2, 0),
        "audit_items": len(audit_log),
    }
    return out_buffer.getvalue(), summary


# ==============================================================================
# STREAMLIT DRAG-AND-DROP UI
# ==============================================================================
def main():
    st.title("📊 OPTIMA Master Database Builder")
    st.write("Drag and drop your raw OPTIMA Excel workbook below to generate the cleaned, validated, and protected **OPTIMA_Master_Database.xlsx**.")

    uploaded_file = st.file_uploader(
        "Drop Excel file here (.xlsx or .xlsm)",
        type=["xlsx", "xlsm"],
        help="Upload your OPTIMA source workbook containing 'Screening log', 'Activity tracking', 'Sample tracking', and 'CFTs consent Monthly 2026'.",
    )

    if uploaded_file is not None:
        try:
            with st.spinner("Processing workbook, validating dates, building cryobox maps & charts..."):
                output_bytes, summary = build_new_workbook(uploaded_file.getvalue())

            st.success(f"Done! Processed `{uploaded_file.name}` successfully.")

            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("Participants", summary["participants"])
            c2.metric("Visits", summary["visits"])
            c3.metric("Lab Samples", summary["lab_samples"])
            c4.metric("CFT Rows", summary["cft_rows"])
            c5.metric("Audit Flags", summary["audit_items"])

            st.download_button(
                label=f"⬇️ Download {OUTPUT_FILE}",
                data=output_bytes,
                file_name=OUTPUT_FILE,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"Failed to process the uploaded Excel file: {e}")


if __name__ == "__main__":
    main()
