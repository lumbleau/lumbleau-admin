<%
'==============================================================================
' Broker order wizard: catalog and shared helpers.
'
' Uses Kent's packages (PackagesInitial in Includes/Basket.asp) and Kent's
' prices (BK_* in Includes/BrokerPricing.asp, same rule as Order.asp), so the
' wizard shows exactly what Order.asp charges.
'
' The wizard writes to the same places the old Courses.asp/Basket.asp flow did:
'   Session("BrokerBasket")              - PackageID => "Amount=N&ServiceType=X"
'   <Uploads>\Brokers\<BrokerUserID>.xml - students waiting to be ordered
' so Order.asp?action=add works unchanged.
'==============================================================================

Const BW_BASKET = "BrokerBasket"

' ServiceType written to every basket line. "0" = standard: Order.asp charges
' each textbook's USPS shipping per student and no shipping on courses.
Const BW_SERVICE_TYPE = "0"

'------------------------------------------------------------------------------
' Programs (step 1). Internal code | address code | name | description
'------------------------------------------------------------------------------
Function BW_Programs()

    If Session("PartnerCode") = "JohnLumbleau" Then
	    BW_Programs = Array( _
		    "AGENT|salesperson|Salesperson License|Salesperson Package S1: Real Estate Principles, Real Estate Practice and one more college course, with exam prep.", _
		    "BROKER|broker|Broker License|Broker Package B1: any 5 of the 9 college courses, with exam prep.", _
            "CE|ce|Continuing Education|The continuing education package for license renewal.", _
		    "SINGLE|courses|Individual Courses|Single college courses, ordered on their own.", _
		    "BOOKS|textbooks|Textbooks|Printed textbooks and workbooks.")
    Else
	        BW_Programs = Array( _
		    "AGENT|salesperson|Salesperson License|Salesperson Package S1: Real Estate Principles, Real Estate Practice and one more college course, with exam prep.", _
		    "BROKER|broker|Broker License|Broker Package B1: any 5 of the 9 college courses, with exam prep.", _
		    "SINGLE|courses|Individual Courses|Single college courses, ordered on their own.", _
		    "BOOKS|textbooks|Textbooks|Printed textbooks and workbooks.")
    End If
End Function

Function BW_ProgramField(strProgram, intField)
	Dim p, a
	BW_ProgramField = ""
	For Each p In BW_Programs()
		a = Split(p, "|")
		If a(0) = UCase(strProgram & "") Then
			BW_ProgramField = a(intField)
			Exit Function
		End If
	Next
End Function

Function BW_ProgramName(strProgram)
	BW_ProgramName = BW_ProgramField(strProgram, 2)
End Function

Function BW_PublicProgram(strProgram)
	BW_PublicProgram = BW_ProgramField(strProgram, 1)
End Function

' Address code (or internal code) -> internal code. Old "agent" addresses still work.
Function BW_InternalProgram(strCode)
	Dim p, a, c
	c = LCase(Trim(strCode & ""))
	BW_InternalProgram = ""
	If c = "agent" Then c = "salesperson"
	If c = "books" Then c = "textbooks"
	For Each p In BW_Programs()
		a = Split(p, "|")
		If LCase(a(1)) = c Or LCase(a(0)) = c Then
			BW_InternalProgram = a(0)
			Exit Function
		End If
	Next
End Function

' Products tab group for each program (brokerproducts.asp)
Function BW_ProgramGroup(strProgram)
	Select Case UCase(strProgram & "")
		Case "AGENT":  BW_ProgramGroup = "Salesperson License"
		Case "BROKER": BW_ProgramGroup = "Broker License"
		Case "SINGLE": BW_ProgramGroup = "Individual Courses"
		Case "CE":     BW_ProgramGroup = "Continuing Education"
		Case "BOOKS":  BW_ProgramGroup = "Textbooks"
		Case Else:     BW_ProgramGroup = ""
	End Select
End Function

' Package carrier shown on a program's page ("" = no package)
Function BW_ProgramPackage(strProgram)
	Select Case UCase(strProgram & "")
		Case "AGENT":  BW_ProgramPackage = "1_10"
		Case "BROKER": BW_ProgramPackage = "3_1"
		Case Else:     BW_ProgramPackage = ""
	End Select
End Function

'------------------------------------------------------------------------------
' Catalog. One line per item:  PackageID|Section heading|Label
' Package programs list their package's courses; the others list items.
'------------------------------------------------------------------------------
Function BW_Catalog(strProgram)
	Dim s
	s = ""
	Select Case UCase(strProgram & "")
		Case "AGENT"
			s = s & "1_1|Courses|Real Estate Principles" & vbLf
			s = s & "1_2|Courses|Real Estate Practice" & vbLf
			s = s & "1_3|Courses|Real Estate Finance" & vbLf
			s = s & "1_4|Courses|Real Estate Appraisal" & vbLf
			s = s & "1_5|Courses|Legal Aspects of Real Estate" & vbLf
			s = s & "1_6|Courses|Real Estate Economics" & vbLf
			s = s & "1_7|Courses|Escrow" & vbLf
            If Session("PartnerCode") = "JohnLumbleau" Then
                s = s & "1_8|Courses|Property Management" & vbLf
            End If
			s = s & "1_9|Courses|Mortgage Lending" & vbLf
		Case "BROKER"
			s = s & "3_10|Courses|Real Estate Principles" & vbLf
			s = s & "3_2|Courses|Real Estate Practice" & vbLf
			s = s & "3_3|Courses|Real Estate Finance" & vbLf
			s = s & "3_4|Courses|Real Estate Appraisal" & vbLf
			s = s & "3_5|Courses|Legal Aspects of Real Estate" & vbLf
			s = s & "3_6|Courses|Real Estate Economics" & vbLf
			s = s & "3_7|Courses|Escrow" & vbLf
            If Session("PartnerCode") = "JohnLumbleau" Then
			    s = s & "3_8|Courses|Property Management" & vbLf
            End If
			s = s & "3_9|Courses|Mortgage Lending" & vbLf
		Case "SINGLE"
			s = s & "3_10i|College courses|Real Estate Principles" & vbLf
			s = s & "3_2i|College courses|Real Estate Practice" & vbLf
			s = s & "3_3i|College courses|Real Estate Finance" & vbLf
			s = s & "3_4i|College courses|Real Estate Appraisal" & vbLf
			s = s & "3_5i|College courses|Legal Aspects of Real Estate" & vbLf
			s = s & "3_6i|College courses|Real Estate Economics" & vbLf
			s = s & "3_7i|College courses|Escrow" & vbLf
            If Session("PartnerCode") = "JohnLumbleau" Then
			    s = s & "3_8i|College courses|Property Management" & vbLf
            End If
			s = s & "3_9i|College courses|Mortgage Lending" & vbLf
		Case "CE"
            If Session("PartnerCode") = "JohnLumbleau" Then
			    s = s & "CE|Continuing Education|Continuing Education package (all CE courses)" & vbLf
			    s = s & "CEBook|Continuing Education|Printed Continuing Education Textbook" & vbLf
            End If
		Case "BOOKS"
			s = s & "P1|Printed textbooks|Lumbleau Exam-Passing Workbook" & vbLf
			s = s & "P2|Printed textbooks|Real Estate Principles Textbook" & vbLf
			s = s & "P3|Printed textbooks|Real Estate Practice Textbook" & vbLf
			s = s & "P4|Printed textbooks|Real Estate Finance Textbook" & vbLf
			s = s & "P5|Printed textbooks|Real Estate Appraisal Textbook" & vbLf
			s = s & "P6|Printed textbooks|Real Estate Economics Textbook" & vbLf
			s = s & "P7|Printed textbooks|Real Estate Law Textbook" & vbLf
			s = s & "P8|Printed textbooks|Loan Brokering Textbook" & vbLf
            If Session("PartnerCode") = "JohnLumbleau" Then
			    s = s & "P9|Printed textbooks|Property Management Textbook" & vbLf
            End If
			s = s & "P10|Printed textbooks|Escrow Textbook" & vbLf
            If Session("PartnerCode") = "JohnLumbleau" Then
			    s = s & "CEBook|Printed textbooks|Continuing Education Textbook" & vbLf
            End If
	End Select
	If Len(s) > 0 Then s = Left(s, Len(s) - 1)
	BW_Catalog = s
End Function

' Label for any basket key, whichever program it belongs to.
Function BW_Label(strPackageID)
	Dim p, a, strLine, arrF
	If Len(BK_PackageName(strPackageID)) > 0 Then
		BW_Label = BK_PackageName(strPackageID)
		Exit Function
	End If
	For Each p In BW_Programs()
		a = Split(p, "|")
		For Each strLine In Split(BW_Catalog(a(0)), vbLf)
			arrF = Split(strLine, "|")
			If UBound(arrF) >= 2 Then
				If arrF(0) = strPackageID Then
					BW_Label = arrF(2)
					Exit Function
				End If
			End If
		Next
	Next
	BW_Label = strPackageID
End Function

Function BW_ClassID(objPackages, strID)
	BW_ClassID = ""
	If objPackages.Exists(strID) Then BW_ClassID = GetValueByParamName(objPackages(strID), "ClassID") & ""
End Function

Function BW_JsNum(dbl)
	BW_JsNum = Replace(CStr(dbl), ",", ".")
End Function

'------------------------------------------------------------------------------
' Basket
'------------------------------------------------------------------------------
' Every line is bought once per student, so Amount = number of students.
Sub BW_SetBasketAmounts(objBasket, intStudents)
	Dim k, s
	For Each k In objBasket.Keys
		s = objBasket(k)
		UpdateQueryString s, "Amount", CStr(intStudents)
		UpdateQueryString s, "ServiceType", BW_SERVICE_TYPE
		objBasket(k) = s
	Next
End Sub

'------------------------------------------------------------------------------
' Students waiting to be ordered (same XML file Import.asp and Order.asp use)
'------------------------------------------------------------------------------
Function BW_StudentsFile()
	BW_StudentsFile = g_PhysicalUploadFilesPath & "\Brokers\" & Session("UserID") & ".xml"
End Function

Function BW_LoadStudents()
	Dim objXML
	Set objXML = Server.CreateObject("Microsoft.XMLDOM")
	objXML.async = False
	If Not objXML.load(BW_StudentsFile()) Then objXML.loadXML "<students></students>"
	Set BW_LoadStudents = objXML
End Function

Function BW_StudentCount()
	BW_StudentCount = BW_LoadStudents().getElementsByTagName("student").length
End Function

Sub BW_SaveStudents(objXML)
	If objXML.getElementsByTagName("student").length > 0 Then
		objXML.save BW_StudentsFile()
	Else
		BW_DeleteStudentsFile
	End If
End Sub

Sub BW_DeleteStudentsFile()
	Dim objFSO, strPath
	strPath = BW_StudentsFile()
	Set objFSO = Server.CreateObject("Scripting.FileSystemObject")
	If objFSO.FileExists(strPath) Then objFSO.DeleteFile strPath
	Set objFSO = Nothing
End Sub

Function BW_StudentInList(objXML, strUserID, strEmail)
	Dim objList, i, objNode
	BW_StudentInList = False
	Set objList = objXML.getElementsByTagName("student")
	For i = 0 To objList.length - 1
		Set objNode = objList.item(i)
		If Len(strUserID) > 0 And (objNode.getAttribute("UserID") & "") = strUserID Then BW_StudentInList = True
		If Len(strEmail) > 0 And LCase(objNode.getAttribute("Email") & "") = LCase(strEmail) Then BW_StudentInList = True
	Next
End Function

Sub BW_RemoveStudent(strIndex)
	Dim objXML, objList, objNode
	If Not IsNumeric(strIndex) Or Len(strIndex) = 0 Then Exit Sub
	Set objXML = BW_LoadStudents()
	Set objList = objXML.getElementsByTagName("student")
	If CInt(strIndex) >= 0 And CInt(strIndex) < objList.length Then
		Set objNode = objList.item(CInt(strIndex))
		objNode.parentNode.removeChild objNode
		BW_SaveStudents objXML
	End If
End Sub

' New student: same fields and validation as Import.asp (type=single).
Function BW_AddNewStudent(objConnection)
	Dim strResult, strPassword, strFirstName, strLastName, strEmail, strAddress1, strAddress2
	Dim strCity, strStateID, strZipCode, strPhone, strFax, strLicenseState, strLicenseExamDate
	Dim objXML, objNode

	strResult = ""
	strResult = strResult & RequestVariableEx ("Password", "Password", strPassword, VN_INT_VARIABLES_NAME, 6, 20, true)
	strResult = strResult & RequestVariableEx ("FirstName", "First Name", strFirstName, VN_INT_VARIABLES_STRING, null, 25, true)
	strResult = strResult & RequestVariableEx ("LastName", "Last Name", strLastName, VN_INT_VARIABLES_STRING, null, 25, true)
	strResult = strResult & RequestVariableEx ("Email", "E-Mail", strEmail, VN_INT_VARIABLES_STRING, null, 100, true)
	strResult = strResult & RequestVariableEx ("Address1", "Address #1", strAddress1, VN_INT_VARIABLES_STRING, null, 50, true)
	strResult = strResult & RequestVariableEx ("Address2", "Address #2", strAddress2, VN_INT_VARIABLES_STRING, null, 50, false)
	strResult = strResult & RequestVariableEx ("City", "City", strCity, VN_INT_VARIABLES_STRING, 1, 30, true)
	strResult = strResult & RequestVariableEx ("StateID", "State", strStateID, VN_INT_VARIABLES_STRING, null, null, true)
	strResult = strResult & RequestVariableEx ("ZipCode", "Zip Code", strZipCode, VN_INT_VARIABLES_STRING, null, 12, true)
	strResult = strResult & RequestVariableEx ("Phone", "Phone", strPhone, VN_INT_VARIABLES_STRING, null, 20, true)
	strResult = strResult & RequestVariableEx ("Fax", "Fax", strFax, VN_INT_VARIABLES_STRING, null, 20, false)
	strResult = strResult & RequestVariableEx ("LicenseState", "License State", strLicenseState, VN_INT_VARIABLES_STRING, null, 2, true)
	strResult = strResult & RequestVariableEx ("LicenseExamDate", "License Exam Date", strLicenseExamDate, VN_INT_VARIABLES_DATE, null, null, false)
	If Len(strResult) > 0 Then
		BW_AddNewStudent = strResult
		Exit Function
	End If

	Set objXML = BW_LoadStudents()
	If BW_StudentInList(objXML, "", strEmail) Then
		BW_AddNewStudent = Server.HTMLEncode(strEmail) & " is already in this order."
		Exit Function
	End If
	If ValidateLogin(objConnection, strEmail, "") Then
		BW_AddNewStudent = "An account with the email " & Server.HTMLEncode(strEmail) & " already exists. " & _
			"If this is one of your students, add them with <b>Find an existing student</b> instead."
		Exit Function
	End If

	' Order.asp uses the Email attribute as the new student's login.
	Set objNode = objXML.createNode(1, "student", "")
	objNode.setAttribute "Login", strEmail
	objNode.setAttribute "Password", strPassword
	objNode.setAttribute "FirstName", strFirstName
	objNode.setAttribute "LastName", strLastName
	objNode.setAttribute "Email", strEmail
	objNode.setAttribute "Address1", strAddress1
	objNode.setAttribute "Address2", strAddress2
	objNode.setAttribute "City", strCity
	objNode.setAttribute "StateID", strStateID
	objNode.setAttribute "ZipCode", strZipCode
	objNode.setAttribute "Phone", strPhone
	objNode.setAttribute "Fax", strFax
	objNode.setAttribute "LicenseState", strLicenseState
	objNode.setAttribute "LicenseExamDate", strLicenseExamDate
	objXML.documentElement.appendChild objNode
	BW_SaveStudents objXML
	BW_AddNewStudent = ""
End Function

' Existing student: only students that belong to this broker can be added.
' Unlike Import.asp?type=existing, this does NOT clear the other students.
Function BW_AddExistingStudent(objConnection, strStudentUserID)
	Dim strSQL, objRS, objXML, objNode
	BW_AddExistingStudent = ""
	If Len(strStudentUserID) <> 24 Then
		BW_AddExistingStudent = "Student not found."
		Exit Function
	End If

	strSQL = "SELECT TOP 1 u.UserID, u.Login, u.FirstName, u.LastName, u.Email, c.City, c.StateID, c.ZipCode, c.Phone " & _
		"FROM Users u INNER JOIN Customers c ON c.UserID = u.UserID " & _
		"WHERE u.IsActive = 1 AND u.UserID = " & StrToDB(strStudentUserID) & " AND c.BrokerID = " & StrToDB(Session("UserID")) & " " & _
		"ORDER BY c.RegistrationDate DESC"
	Set objRS = RecordSetOpen(objConnection, strSQL, "", "", "", "")
	If objRS.EOF Then
		objRS.Close
		BW_AddExistingStudent = "Student not found."
		Exit Function
	End If

	Set objXML = BW_LoadStudents()
	If BW_StudentInList(objXML, strStudentUserID, Var2Str(objRS("Email"))) Then
		objRS.Close
		BW_AddExistingStudent = "That student is already in this order."
		Exit Function
	End If

	' Order.asp only needs UserID for an existing student; the rest is for display.
	Set objNode = objXML.createNode(1, "student", "")
	objNode.setAttribute "UserID", Var2Str(objRS("UserID"))
	objNode.setAttribute "Login", Var2Str(objRS("Login"))
	objNode.setAttribute "FirstName", Var2Str(objRS("FirstName"))
	objNode.setAttribute "LastName", Var2Str(objRS("LastName"))
	objNode.setAttribute "Email", Var2Str(objRS("Email"))
	objNode.setAttribute "City", Var2Str(objRS("City"))
	objNode.setAttribute "StateID", Var2Str(objRS("StateID"))
	objNode.setAttribute "ZipCode", Var2Str(objRS("ZipCode"))
	objNode.setAttribute "Phone", Var2Str(objRS("Phone"))
	objXML.documentElement.appendChild objNode
	objRS.Close
	Set objRS = Nothing
	BW_SaveStudents objXML
End Function
%>
