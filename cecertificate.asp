<!-- #include file="Includes/begin.asp" -->
<%
Sub Main (objConnection)
		
	strUserID = Request("UserID")
	strExamID = Request("ExamID")
	strCEHistory = Request("CEHistory")
		
	Session("ExamID") = Request("ExamID")
	Session("CEHistory") = Request("CEHistory")

	if Len(strUserID) = 0 then
		strUserID = Session("UserID")
	end if

	strTemplate = "\Public\cecertificate.tpl"

	'FOR CE, I DON'T UPDATE THE CERTIFICATE FIELD IN THE PracticeExamSessions TABLE WHEN THE STUDENT FINISHES THE EXAM.  INSTEAD, I JUST GATHER THE NEEDED INFO FOR THE CERTIFICATE HERE:
	'''DATEDIFF() If is date1 > date2, then the function returns a negative number
	'''In other words, if 6-22-2023 is later than the completed date
	'''(or more clearly, the completed date is before 6-22-2023), then the function returns a negative number and the previous
	'''DRE numbers are used
	strSQL = "Select IsNull(s.StartDate, Max(o.Date)) 'StartDate', Replace(ep.ExamName, 'CE - ', '') 'ExamName', " & _
	"Case " & _
	"	When ep.CourseNumber = '5107 1044' And DateDiff(day, '1-19-2023', s.CompletedDate) <= 0 Then 12 " & _
	"	Else ep.Hours " & _
	"End 'Hours', " & _
	"c.RegistrationDate, DATEADD(Year, -1, c.LockDate) 'LockDate', s.CompletedDate, u.FirstName, u.LastName, u.Email, c.Address1, IsNull(c.Address2, '') 'Address2', c.City, c.StateID, c.ZipCode, c.LicenseNo, " & _
		"Case " & _
			
		"	When ep.CourseNumber = '5107 1048' And DateDiff(day, '6-22-2023', s.CompletedDate) <= 0 Then '5107 1036' " & _
		"	When ep.CourseNumber = '5107 1049' And DateDiff(day, '6-22-2023', s.CompletedDate) <= 0 Then '5107 1039' " & _
		"	When ep.CourseNumber = '5107 1038' And DateDiff(day, '6-22-2023', s.CompletedDate) <= 0 Then '5107 1044' " & _
		"	When ep.CourseNumber = '5107 1052' And DateDiff(day, '6-22-2023', s.CompletedDate) <= 0 Then '5107 1041' " & _
		"	When ep.CourseNumber = '5107 1050' And DateDiff(day, '6-22-2023', s.CompletedDate) <= 0 Then '5107 1042' " & _
		"	When ep.CourseNumber = '5107 1051' And DateDiff(day, '6-22-2023', s.CompletedDate) <= 0 Then '5107 1043' " & _
		"	When ep.CourseNumber = '5107 1054' And DateDiff(day, '12-5-2024', s.CompletedDate) <= 0 Then '5107 1046' " & _
		"	When ep.CourseNumber = '5107 1046' And DateDiff(day, '12-5-2026', s.CompletedDate) >= 0 Then '5107 1063' " & _
		"	When ep.CourseNumber = '5107 1046' And DateDiff(day, '12-5-2024', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1054' " & _
		"	When ep.CourseNumber = '5107 1062' And DateDiff(day, '9-30-2026', IsNull(s.StartDate, Max(o.Date))) < 0 Then '5107 1053' " & _
		"	When ep.CourseNumber = '5107 1054' And DateDiff(day, '12-5-2026', s.CompletedDate) >= 0 Then '5107 1063' " & _
		"	When ep.CourseNumber = '5107 1044' And DateDiff(day, '1-29-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1055' " & _
		"	When ep.CourseNumber = '5107 1055' And DateDiff(day, '2-12-2025', s.CompletedDate) <= 0 Then '5107 1044' " & _
		"	When ep.CourseNumber = '5107 1052' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1060' " & _
		"	When ep.CourseNumber = '5107 1050' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1058' " & _
		"	When ep.CourseNumber = '5107 1051' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1061' " & _
		"	When ep.CourseNumber = '5107 1049' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1057' " & _
		"	When ep.CourseNumber = '5107 1047' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1056' " & _
		"	When ep.CourseNumber = '5107 1044' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1055' " & _
		"	When ep.CourseNumber = '5107 1048' And DateDiff(day, '6-23-2025', IsNull(s.StartDate, Max(o.Date))) >= 0 Then '5107 1059' " & _
	
						
			
		"	Else ep.CourseNumber " & _
		"End 'CourseNumber' " & _ 
	"From Customers c " & _
	"Inner Join Users u On u.UserID = c.UserID " & _
	"Inner Join Orders o On o.UserID = u.UserID "

	If strCEHistory = "Y" Then
        strSQL = strSQL & "Inner Join CertificateHistory s On s.UserID = u.UserID " & _
                            "And s.OrderID = o.OrderID "
    Else
		strSQL = strSQL & "Inner Join PracticeExamSessions s On s.UserID = u.UserID "
	End If

	strSQL = strSQL & _
	"Inner Join Orders2Classes o2c On o2c.OrderID = o.OrderID " & _
	"Inner Join Classes2ExamPassingCourses c2e On c2e.ClassID = o2c.ClassID " & _
	"Inner Join PracticeExams e On e.ExamID = s.ExamID " & _
	"Inner Join ExamPassingCourses ep On ep.CourseID = e.CourseID " & _
	"Where c.UserID = " & StrToDB(strUserID) & " " & _
	"And o.IsSuccessful = 1 " & _
	"And e.ExamID = '" & strExamID & "' " & _
	"Group By ep.ExamName, ep.Hours, c.RegistrationDate, c.LockDate, s.CompletedDate, u.FirstName, u.LastName, u.Email, c.Address1, c.Address2, c.City, c.StateID, c.ZipCode, c.LicenseNo, ep.CourseNumber, s.StartDate Order By ep.ExamName "

	Set cmdProc = Server.CreateObject("ADODB.Command")
	Set cmdProc.ActiveConnection = objConnection
	cmdProc.CommandText = strSQL
	cmdProc.CommandType = adCmdText
	Set objRecordSet = cmdProc.Execute()

	If Err.Number <> 0 Then Exit Sub
		
	Do While Not objRecordSet.EOF

		'There are multiples of these two fields
		strExamName = "examname="
		strHours = "hours="

		strExamName = strExamName & Var2Str(objRecordSet("ExamName"))
		strHours = strHours & Var2Str(objRecordSet("Hours"))

        ''NEW LOCK DATE PROCESSING
        strDateCourse = FormatDateTime(Var2Str(objRecordSet("StartDate")), 2)

        If Not IsNull(objRecordSet("CompletedDate")) Then
			strDateCert = FormatDateTime(Var2Str(objRecordSet("CompletedDate")), 2)
		End If

		strName = "name=" & Var2Str(objRecordSet("FirstName")) & " " & Var2Str(objRecordSet("LastName"))
		strEmail = Var2Str(objRecordSet("Email"))
		strAddress = "address=" & Var2Str(objRecordSet("Address1"))

		If Var2Str(objRecordSet("Address2")) <> "" Then
			strAddress = strAddress & ", " & Var2Str(objRecordSet("Address2"))
		End If

		strCity = "city=" & Var2Str(objRecordSet("City"))
		strState = "state=" & Var2Str(objRecordSet("StateID"))
		strZip = "zip=" & Var2Str(objRecordSet("ZipCode"))
		strDRENumber = "drenumber=" & Var2Str(objRecordSet("CourseNumber"))

		If Var2Str(objRecordSet("ExamName")) = "Economics and Real Estate" Or Var2Str(objRecordSet("ExamName")) = "Real Estate Contracts" Then
			strCategory = "category=" & "Consumer Protection"
		Else
			strCategory = "category=" & Var2Str(objRecordSet("ExamName"))
		End If

		strLicense = "license=" & Var2Str(objRecordSet("LicenseNo"))

		objRecordSet.MoveNext

	Loop

	objRecordSet.Close
	set objRecordSet = Nothing
		
	If IsDate(strDateCourse) Then
		strDateCourse = "datecoursestarted=" & CStr(Month(strDateCourse) & "/" & Day(strDateCourse) & "/" & Year(strDateCourse))
	Else
		strDateCourse = "datecoursestarted="
	End If

	If IsDate(strDateCert) Then
		strDateCert = "datecertificate=" & CStr(Month(strDateCert) & "/" & Day(strDateCert) & "/" & Year(strDateCert))
	Else
		strDateCert = "datecertificate="
	End If

    If Request("SendEmail") = "Y" Then
        'Send certificate or notice of failure in email
        If Request("Success") = "true" Then
            If strCEHistory = "Y" Then
                json = "{""EmailID"":6,""EntityID"":""" & strUserID & """,""ExamID"":""" & strExamID & """,""History"":1}"
            Else
                json = "{""EmailID"":6,""EntityID"":""" & strUserID & """,""ExamID"":""" & strExamID & """}"
            End If
        Else
            json = "{""EmailID"":7,""EntityID"":""" & strUserID & """,""ExamID"":""" & strExamID & """}"
        End If

		Set http = Server.CreateObject("MSXML2.ServerXMLHTTP.6.0")

        If InStr(Request.ServerVariables("SERVER_NAME"), "localhost") > 0 Then
            WebAPIURL = "http://localhost:1256/api/email"
        Else
            WebAPIURL = g_strPublicURL & "/CollegeCourseExams/api/email"
            'WebAPIURL = "https://lumbleauschool.com/CollegeCourseExams/api/email"
        End If

        http.Open "POST", WebAPIURL, False
        http.setRequestHeader "Content-Type", "application/json"
        http.setRequestHeader "Accept", "application/json"
        http.Send json

        If http.Status = 200 Then
            intResult = VN_INT_SENT
        Else
            intResult = VN_INT_OK
            strErrorMessage = "Error sending email = " & http.responseText
        End If

		Set http = Nothing

	End If

    If Request("ViewCertificate") = "N" Then
		'No email is sent if student is just looking at the "Print Completion Certs" page
		Response.Redirect("ContinuingEducationCourses.asp")
	Else
        intResult = CreatePage(g_strTemplatePath & strTemplate, strExamName, strHours, strDateCourse, strDRENumber, strDateCert, strName, strAddress, strCity, strState, strZip, strCategory, strLicense)
    End If
		
	objConnection.Close

End Sub
	
Global "Main (objConnection)", true
%>

<!-- #include file="Includes/end.asp" -->
