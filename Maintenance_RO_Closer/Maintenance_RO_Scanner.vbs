'=====================================================================================
' Maintenance RO Status Scanner
' Part of the CDK DMS Automation Suite
'
' Purpose: Scans a sequence set of ROs and logs their current state.
' Format: RO: 123456 - State: Ready To Post
'=====================================================================================

Option Explicit

' --- Execution Parameters ---
Dim SEQ_PROMPT: SEQ_PROMPT = "ENTER SEQUENCE NUMBER"
Dim MAIN_PROMPT: MAIN_PROMPT = "R.O. NUMBER"
Dim REPORT_FILE_PATH: REPORT_FILE_PATH = "C:\Temp_alt\CDK\Maintenance_RO_Closer\RO_Status_Report.txt"
Dim LOG_FILE_PATH: LOG_FILE_PATH = "C:\Temp_alt\CDK\Maintenance_RO_Closer\Maintenance_RO_Scanner.log"
Dim DEBUG_LEVEL: DEBUG_LEVEL = 2 ' 1=Error, 2=Info
Dim MAX_SEQUENCES: MAX_SEQUENCES = 500

' --- CDK Objects ---
Dim bzhao: Set bzhao = CreateObject("BZWhll.WhllObj")

' --- Main Loop ---
Sub RunScanner()
    Dim fso, ts, i, screenContent
    Dim roNum, roStatus

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Initialize Report File (Overwrite)
    On Error Resume Next
    Set ts = fso.CreateTextFile(REPORT_FILE_PATH, True)
    If Err.Number <> 0 Then
        MsgBox "Failed to create report file at: " & REPORT_FILE_PATH, vbCritical
        Exit Sub
    End If
    On Error GoTo 0
    ts.Close
    
    ' Connect to terminal
    On Error Resume Next
    bzhao.Connect ""
    If Err.Number <> 0 Then
        MsgBox "Failed to connect to BlueZone terminal session.", vbCritical
        Exit Sub
    End If
    On Error GoTo 0
    
    LogResult "INFO", "Starting RO Status Scan (1 to " & MAX_SEQUENCES & ")"
    
    For i = 1 To MAX_SEQUENCES
        ' Ensure we are at a prompt that accepts sequence numbers
        ' This script assumes you are already in the list screen where sequences are entered.
        
        ' Enter Sequence Number
        bzhao.SendKey CStr(i)
        bzhao.SendKey "<NumpadEnter>"
        bzhao.Pause 500
        
        ' Check for "DOES NOT EXIST"
        bzhao.ReadScreen screenContent, 1920, 1, 1
        If InStr(1, screenContent, "DOES NOT EXIST", vbTextCompare) > 0 Then
            LogResult "INFO", "Reached end of sequence set at: " & i
            Exit For
        End If
        
        ' Wait for screen to finish drawing (COMMAND: prompt)
        WaitForText "COMMAND:|O.K. TO CLOSE RO" 
        
        ' Scrape Data
        bzhao.ReadScreen screenContent, 1920, 1, 1
        roNum = GetValueFromPattern(screenContent, "RO:", 10)
        roStatus = GetValueFromPattern(screenContent, "RO STATUS:", 30)
        
        If roNum <> "" Then
            Dim reportLine
            reportLine = "RO: " & roNum & " - State: " & roStatus
            WriteToReport reportLine
            LogResult "INFO", "Scanned: " & reportLine
        End If

        ' Return to list
        bzhao.SendKey "E"
        bzhao.SendKey "<NumpadEnter>"
        bzhao.Pause 500
    Next

    ' Final graceful disconnect
    On Error Resume Next
    If Not bzhao Is Nothing Then bzhao.Disconnect
    On Error GoTo 0

    LogResult "INFO", "Scan complete."
    MsgBox "RO Status Scan Finished. Results saved to: " & REPORT_FILE_PATH, vbInformation
End Sub

' --- Helper Subroutines & Functions ---

Function GetValueFromPattern(screenContent, label, fieldWidth)
    Dim pos, rawValue
    pos = InStr(1, screenContent, label, vbTextCompare)
    If pos > 0 Then
        ' Skip the label itself
        pos = pos + Len(label)
        ' Read the fixed-width field and trim
        rawValue = Mid(screenContent, pos, fieldWidth)
        ' Secondary check: if there is a colon in the field, we might have hit another label
        Dim colonPos
        colonPos = InStr(1, rawValue, ":")
        If colonPos > 0 Then
            rawValue = Left(rawValue, colonPos - 1)
        End If
        GetValueFromPattern = Trim(rawValue)
    Else
        GetValueFromPattern = ""
    End If
End Function

Sub WriteToReport(text)
    Dim fso, ts
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(REPORT_FILE_PATH, 8, True) ' 8 = ForAppending
    ts.WriteLine text
    ts.Close
End Sub

Sub WaitForText(targetText)
    Dim elapsed, screenContent, targets, found, i
    targets = Split(targetText, "|")
    elapsed = 0
    
    Do
        bzhao.Pause 200
        elapsed = elapsed + 200
        
        bzhao.ReadScreen screenContent, 1920, 1, 1
        
        found = False
        For i = 0 To UBound(targets)
            If InStr(1, screenContent, targets(i), vbTextCompare) > 0 Then
                found = True
                Exit For
            End If
        Next
        
        If found Then Exit Sub

        If elapsed >= 10000 Then 
            LogResult "ERROR", "Timeout waiting for: " & targetText
            Exit Sub
        End If
    Loop
End Sub

Sub LogResult(logType, message)
    Dim fso, logFile, typeLevel
    Select Case UCase(logType)
        Case "ERROR": typeLevel = 1
        Case "INFO": typeLevel = 2
        Case Else: typeLevel = 2
    End Select
    
    If typeLevel <= DEBUG_LEVEL Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        On Error Resume Next
        Set logFile = fso.OpenTextFile(LOG_FILE_PATH, 8, True)
        If Err.Number = 0 Then
            logFile.WriteLine Now & " [" & logType & "] " & message
            logFile.Close
        End If
        On Error GoTo 0
        Set logFile = Nothing
        Set fso = Nothing
    End If
End Sub

' Execute
RunScanner
