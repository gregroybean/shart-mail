'---------------------------------------------------------------------------
' NAME     : SEND MAIL
' FILE     : Send-Mail.vbs
' AUTHOR   : Greg Webb
' VERSION  : 1.6
' DATE     : 03-NOV-2021
' PURPOSE  : Sends mail using Collaboration Data Object (CDO).
' REVISIONS: 
' 1.0 [21-SEP-2021] - Created.
' 1.1 [28-SEP-2021] - Added DEBUG_LEVEL and SEND_COUNT.
' 1.2 [30-SEP-2021] - Create/destroy message object each iteration.
' 1.3 [30-SEP-2021] - Added file logging.
' 1.4 [01-OCT-2021] - Added full error logging.
' 1.5 [01-OCT-2021] - Send source as EML attachments.
' 1.6 [03-NOV-2021] - Updates headers to latest list.
'---------------------------------------------------------------------------

Option Explicit

'---------------------------------------------------------------------------
' CONSTANTS
'---------------------------------------------------------------------------
Const PROC_NAME      = "Send Mail"
Const NOERROR        = 0
Const LOG_ENABLED    = True
Const LOG_INFO       = "INFO"
Const LOG_ERROR      = "ERROR"
Const FOR_READING    = 1
Const FOR_WRITING    = 2
Const FOR_APPENDING  = 8
Const SMTP_PORT      = 25
Const SEND_COUNT     = 5
Const PROGRESS_COUNT = 5
Const NEW_MSG_OBJ    = False

'---------------------------------------------------------------------------
' OBJECTS
'---------------------------------------------------------------------------
Dim wshShell
Dim objFSO, objTextFileSubject, objTextFileSource, objMessage

Set wshShell = WScript.CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")

'---------------------------------------------------------------------------
' GLOBAL VARIABLES
'---------------------------------------------------------------------------
Dim g_dtmDateTime, g_strDateTime, g_strDate
Dim g_strScriptPath, g_strLogFile, g_strLogHeader
Dim SEND_FROM, SEND_TO
Dim SMTP_SERVER, SMTP_USERNAME, SMTP_PASSWORD

SMTP_SERVER = "campaign-archive-uat.int.gm.com"
'SMTP_USERNAME = "campaign-archive-uat@campaign-archive-uat.int.gm.com"
'SMTP_PASSWORD = "campaign-archive-uat"

SEND_FROM = "Performance-Driven Marketing <pdm@delivery.gm.com>"
SEND_TO = "campaign-archive-uat@campaign-archive-uat.int.gm.com"
'SEND_TO = "campaign-archive-uat@gm.com"

Main
'---------------------------------------------------------------------------
' NAME   : Main
' PURPOSE: Entry point of the script.
'---------------------------------------------------------------------------
Sub Main()
	Dim strSubject, strBody, strCharset
	Dim ndx, dtmDateTime, strDate, strTime
	Dim min, max, intRandom
	Dim strFileNameSubject, strFileNameSource, strFilePathSubject, strFilePathSource, strFileSourceExt
	
	On Error Resume Next
	
	'------------------------------------------------------------------------
	'INITIALIZATION
	'------------------------------------------------------------------------
	g_dtmDateTime = Now()
	g_strDateTime = FormatDateTime(g_dtmDateTime)
	g_strDate = FormatDate(g_dtmDateTime)
	min = 0
	max = 9
	'Randomize:intRandom = Int(Rnd * (max - min + 1) + min)
	
	strCharset = "utf-8"
	strFileNameSubject = "src-certified-service-subject.txt"
	strFileNameSource = "src-certified-service.eml"
	
	g_strScriptPath = objFSO.GetParentFolderName(WScript.ScriptFullName)
	g_strLogFile = g_strScriptPath & "\" & "SendMail" & "_" & g_strDate & ".txt"
	g_strLogHeader = "TYPE" & vbTab & "MESSAGE"
	LogEntry LOG_INFO, PROC_NAME & " started with send count: " & CStr(FormatNumber(SEND_COUNT, 0, 0, 0, -1))
	
	'------------------------------------------------------------------------
	'PROCESS STATUS REPORT
	'------------------------------------------------------------------------
	'GET SUBJECT
	strFilePathSubject = g_strScriptPath & "\" & strFileNameSubject
	LogEntry LOG_INFO, "Subject file: " & strFilePathSubject
	If objFSO.FileExists(strFilePathSubject) = True Then
		Set objTextFileSubject = objFSO.OpenTextFile(strFilePathSubject, FOR_READING)
		If Not (Err.Number = NOERROR) Then HandleError
		strSubject = objTextFileSubject.ReadLine
		objTextFileSubject.Close
		Set objTextFileSubject = Nothing
		LogEntry LOG_INFO, "Subject: " & strSubject
	Else
		LogEntry LOG_ERROR, "Subject file does not exist: " & strFileNameSubject
	End If
	
	'GET SOURCE
	strFilePathSource = g_strScriptPath & "\" & strFileNameSource
	strFileSourceExt =  UCase(objFSO.GetExtensionName(strFilePathSource))
	LogEntry LOG_INFO, "Source file: " & strFilePathSource
	If objFSO.FileExists(strFilePathSource) = True Then
		If strFileSourceExt = "EML" Then
			LogEntry LOG_INFO, "Source: <attachment>"
		Else
			Set objTextFileSource = objFSO.OpenTextFile(strFilePathSource, FOR_READING)
			If Not (Err.Number = NOERROR) Then HandleError
			'strBody = objTextFileSource.ReadAll
			Do Until objTextFileSource.AtEndOfStream
				strBody = strBody & objTextFileSource.ReadLine & vbCrLf
			Loop
			objTextFileSource.Close
			Set objTextFileSource = Nothing
			LogEntry LOG_INFO, "Source: " & Replace(Left(strBody, 75), vbCrLf, "") & "..."
		End If
	Else
		LogEntry LOG_ERROR, "Source file does not exist: " & strFileNameSource
	End If
	
	If NEW_MSG_OBJ = True Then
		'CREATE INSIDE LOOP
	Else
		Set objMessage = CreateObject("CDO.Message")
		If Not (Err.Number = NOERROR) Then HandleError
		objMessage.From = SEND_FROM
		objMessage.To = SEND_TO
		
		objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
		objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = SMTP_SERVER
		objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = SMTP_PORT
		'objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusername")   = SMTP_USERNAME
		'objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendpassword")   = SMTP_PASSWORD
		objMessage.Configuration.Fields.Update
	End If
	For ndx = 1 To SEND_COUNT
		dtmDateTime = Now()
		strDate = Right("0" & CStr(Day(dtmDateTime)), 2) & "-" & UCase(MonthName(Month(dtmDateTime), True)) & "-" & CStr(Year(dtmDateTime))
		strTime = Right("0" & CStr(Hour(dtmDateTime)), 2) & ":" & Right("0" & CStr(Minute(dtmDateTime)), 2) & ":" & Right("0" & CStr(Second(dtmDateTime)), 2)
		
		If NEW_MSG_OBJ = True Then
			Set objMessage = CreateObject("CDO.Message")
			If Not (Err.Number = NOERROR) Then HandleError
			objMessage.From = SEND_FROM
			objMessage.To = SEND_TO
			
			objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
			objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = SMTP_SERVER
			objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = SMTP_PORT
			'objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusername")   = SMTP_USERNAME
			'objMessage.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendpassword")   = SMTP_PASSWORD
			objMessage.Configuration.Fields.Update
		End If
		
		'SET SUBJECT
		If strFileSourceExt = "EML" Then
			objMessage.Subject = strSubject & " [" & strDate & " " & strTime & "][" & CStr(ndx) & "]"
		Else
			objMessage.Subject = strSubject
		End If
		
		'SET SOURCE
		If strFileSourceExt = "EML" Then
			objMessage.TextBody = strFileNameSource
			objMessage.AddAttachment strFilePathSource
		ElseIf strFileSourceExt = "HTM" Or strFileSourceExt = "HTML" Then
			objMessage.HTMLBody = strBody
			objMessage.HTMLBodyPart.charset = strCharset
		Else
			objMessage.TextBody = strBody
			objMessage.TextBodyPart.charset = strCharset
		End If
		
		Randomize:min=0:max=9:intRandom=Int(Rnd*(max-min+1)+min)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-sent-to") = "greg.roy.bean@gmail.com"
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-promotion-id") = "B200000008" & CStr(intRandom)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-program-id") = "A200000020" & CStr(intRandom)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-campaign-name") = "Truck Legends MyWay Nascar ad hoc"
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-cell-id") = "LN1DN0T"
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-dealer-code") = "19279" & CStr(intRandom)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-vin") = "1GCVKREC2JZ280976" & CStr(intRandom)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-brand") = "Chevrolet"
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-model") = "Silverado 1500"
		Randomize:min=10000:max=99999:intRandom=Int(Rnd*(max-min+1)+min)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-delivery-id") = "120" & CStr(intRandom)
		objMessage.Fields.Item("urn:schemas:mailheader:x-pdma-broadlog-id") = "1959" & CStr(intRandom)
		objMessage.Fields.Update
		
		objMessage.Send
		If Not (Err.Number = NOERROR) Then HandleError
		If NEW_MSG_OBJ = True Then Set objMessage = Nothing
		
		If ndx Mod PROGRESS_COUNT = 0 Then
			LogEntry LOG_INFO, "Completed sending: " & CStr(FormatNumber(ndx,0,0,0,-1))
		End If
	Next
	
	'------------------------------------------------------------------------
	'FINALIZATION
	'------------------------------------------------------------------------
	LogEntry LOG_INFO, PROC_NAME & " completed normally"
	
	EndScript
End Sub

'-----------------------------------------------------------------------------------------------
' NAME   : FORMAT DATE
' PURPOSE: Formats date time  as yyyy-mm-dd.
'-----------------------------------------------------------------------------------------------
Function FormatDate(ByVal argDateTime)
   Dim strDate
   
   On Error Resume Next
   
   FormatDate = ""
   
   strDate = CStr(Year(argDateTime)) & "-" & Right("0" & CStr(Month(argDateTime)), 2) & "-" & Right("0" & CStr(Day(argDateTime)), 2)
   
   FormatDate = strDate
End Function

'-----------------------------------------------------------------------------------------------
' NAME   : FORMAT DATE TIME
' PURPOSE: Formats date time as dd-mmm-yyyy hh:mm:ss.
'-----------------------------------------------------------------------------------------------
Function FormatDateTime(ByVal argDateTime)
   Dim strDate, strTime
   
   On Error Resume Next
   
   FormatDateTime = ""
   
   strDate = Right("0" & CStr(Day(argDateTime)), 2) & "-" & MonthName(Month(argDateTime), True) & "-" & CStr(Year(argDateTime))
   strTime = Right("0" & CStr(Hour(argDateTime)), 2) & ":" & Right("0" & CStr(Minute(argDateTime)), 2) & ":" & Right("0" & CStr(Second(argDateTime)), 2)
   
   FormatDateTime = UCase(strDate) & " " & strTime
End Function

'*************************************************************************************************
' NAME   : LOG ENTRY
' PURPOSE: Writes entry to log file and displays entry to screen.
' INPUT  : argLogEntry
' OUTPUT : None
'*************************************************************************************************
Sub LogEntry(ByVal argLogType, ByVal argLogEntry)
	Dim objLogFile, dtmDateTime, strDateTime
	
	If Not (LOG_ENABLED) Then Exit Sub
	
	dtmDateTime = Now()
	strDateTime = FormatDateTime(dtmDateTime)
	If objFSO.FileExists(g_strLogFile) = False Then
		Set objLogFile = objFSO.OpenTextFile(g_strLogFile, FOR_WRITING, True)
		objLogFile.WriteLine "DATE_TIME" & vbTab & g_strLogHeader
		objLogFile.Close
	End If
	
	Set objLogFile = objFSO.OpenTextFile(g_strLogFile, FOR_APPENDING, True)
	objLogFile.WriteLine strDateTime & vbTab & argLogType & vbTab & argLogEntry
	objLogFile.Close
	Set objLogFile = Nothing
	
	If argLogType = LOG_ERROR Then EndScript
End Sub

'-----------------------------------------------------------------------------------------------
' NAME   : HANDLE ERROR
' PURPOSE: Writes error to the log file.
'-----------------------------------------------------------------------------------------------
Sub HandleError()
	
	LogEntry LOG_ERROR, Err.Description & " (" & CStr(Err.Number) & ")"
	
	Err.Clear
End Sub

'*************************************************************************************************
' NAME   : END SCRIPT
' PURPOSE: cleanup and end script.
'*************************************************************************************************
Sub EndScript()
	
	On Error Goto 0
	
	Set wshShell = Nothing
	Set objFSO = Nothing
	Set objTextFileSubject = Nothing
	Set objTextFileSource = Nothing
	Set objMessage = Nothing
	WScript.Quit
End Sub
