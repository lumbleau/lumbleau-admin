<!-- #include file="Includes/begin.asp" -->
<!-- #include file="Includes/ExamPassing.asp" -->
<!-- #include file="../VNLibs/recordview.asp" -->
<!-- #include file="../VNLibs/recordview.jsp" -->
<!-- #include file="../VNLibs/stringconsts/recordview.asp" -->
<!-- #include file="../VNLibs/stringconsts/classes.asp" -->

<%
function CreateEditForm (objConnection, strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
	dim strResult
	strResult = CreateForm ("CourseQuestionEdit.asp?action=edit&BackUrl=" & Server.URLEncode (Request ("BackUrl")), "post", "application/x-www-form-urlencoded", VN_STR_FORMS_ACTION_EDIT, _
		CreateRow (CreateText ("QuestionNO", "Question #", strQuestionNO, true, 5, 10), CreateSelect ("LicenseState", "License State", "All=All&" & GetSystemValue (objConnection, VN_STR_STATES_ID), strLicenseState, true), CreateSelect ("IsActive", "Is Active", "=Select one&1=Yes&0=No", strIsActive, true), CreateSelect ("CategoryID", "Categories", CreateValuesList ("SELECT CategoryID, CategoryName FROM QuestionCategories  ORDER BY CategoryName ", "=Select one", objConnection), strCategoryID, false)) ,_
		CreateRow (CreateTextArea ("QuestionBody", "Question", strQuestionBody, true, 40)),_
		CreateRow (CreateTextArea ("TextbookReference", "Text book Reference", strTextbookReference, false, 40)),_
		CreateRow (CreateTextArea ("Rationale", "Rationale", strRationale, false, 40), CreateHidden ("QuestionID", strQuestionID)))
	CreateEditForm = strResult
end function

function RequestVariables (objConnection, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
	dim strResult
	strResult =strResult & RequestVariableEx ("CategoryID", "Category", strCategoryID, VN_INT_VARIABLES_NAME, null, 24, false)
	strResult =strResult & RequestVariableEx ("QuestionBody", "Question", strQuestionBody, VN_INT_VARIABLES_STRING, 0, 50000, true)
	strResult =strResult & RequestVariableEx ("TextbookReference", "Text book Reference", strTextbookReference, VN_INT_VARIABLES_STRING, 0, 5000, false)
	strResult =strResult & RequestVariableEx ("Rationale", "Rationale", strRationale, VN_INT_VARIABLES_STRING, 0, 50000, false)
	strResult =strResult & RequestVariableEx ("LicenseState", "License State", strLicenseState, VN_INT_VARIABLES_STRING, 1, 3, tru)
	strResult =strResult & RequestVariableEx ("IsActive", "Is Active", strIsActive, VN_INT_VARIABLES_NUMBER, 0, 99999999, true)
	strResult =strResult & RequestVariableEx ("QuestionNO", "Question #", strQuestionNO, VN_INT_VARIABLES_NUMBER, 0, 99999999, true)
	if Len (strResult) = 0 then
		if ValidateLogin (objConnection, strLogin, strUserID) then
			strResult = strResult & FillTemplate (VN_STR_USERS_LOGIN_ALREADY_EXISTS, "Title=" & strLogin, "Message=" & VN_STR_VARIABLES_EMPTY_VALUE)
		end if
	end if
	RequestVariables = strResult
end function

sub Main (objConnection)
	dim strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	strTemplate = "\Admin\main.tpl"

	dim strAction, intResult, strErrorMessage
	intResult = VN_INT_OK
	strAction = Request ("action")
	strErrorMessage = ""

	dim intPageSize, intAbsolutePage
	dim strOrderString, strSearchString
	RequestPageProperties intPageSize, intAbsolutePage, g_intDefaultPageSize, g_intMaxPageSize

	dim  strExamID, strExamName, strDRENumber, strPassingScore, strDescription, strIsActive, strBackUrl, strQuestionNO
	strQuestionID = Request ("QuestionID")
	If Len(strQuestionID) = 0 Then strQuestionID = ""
	strBackUrl = Request ("BackUrl")

	select case strAction
		case "edit"
			strErrorMessage = RequestVariables (objConnection, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
			if Len (strErrorMessage) = 0 then
				intResult = CourseQuestionSet (objConnection, strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
				if Err.Number <> 0 then exit sub
			end if
		case else
			intResult = CourseQuestionGet (objConnection, strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
			if Err.Number <> 0 then exit sub
	end select

	select case intResult
		case VN_INT_OK, VN_INT_GET, VN_INT_SET
			bBigLength = true
			if intResult = VN_INT_SET then
				strBodyContent = CreateMessage (VN_STR_DATABASE_RECORD_WAS_UPDATED) &_
					CreateEditForm (objConnection, strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
			else
				strBodyContent = CreateErrorMessage (strErrorMessage) &_
					CreateEditForm (objConnection, strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
			end if
		case VN_INT_RECORD_NOT_FOUND
			bBigLength = false
			strCustomerName = VN_STR_UNKNOWN
			strBodyContent = CreateMessage (VN_STR_DATABASE_RECORD_NOT_FOUND)
		case else
			bBigLength = false
			strCustomerName = VN_STR_UNKNOWN
			strBodyContent = CreateErrorMessage (VN_STR_UNKNOWN_ERROR)
	end select


	strOrderString = CreateOrderString (4)
	strSQL = "SELECT  AnswerID, AnswerText as [Answer Text], AnswerDescription as [Answer Description], " & VarToLable ("IsCorrect", "[Is Correct]", "1=Yes&0=No") & " FROM CourseAnswers  WHERE QuestionID=" & StrToDB(strQuestionID) &_
				strSearchString & " " & strOrderString
	strBodyContent = strBodyContent & "<br><br><b>Exam Passing Answer from Questions:</b><br>"  &_
	CreateStandardRecordsView (objConnection, 50, strSQL, null, intAbsolutePage, g_intPageInGroup, "PExamAnswer", rsEdit or rsDelete, "QuestionID=" & strQuestionID & "&BackUrl=" & Server.URLEncode(strBackUrl) )
	if Err.Number <> 0 then exit sub


	strBreadCrumbsNav = ""
	strHeader = "Edit Online Exams"
	strMainMenu = CreateMainMenu ("Students", "Customers.asp?sortup=2", false, _
					"Orders", "Orders.asp?SortDown=3", false, _
					"Brokers", "Brokers.asp?sortup=2", false, _
					"Classes", "Classes.asp?sortup=2", false, _
					"Online Exams", "OnlineExams.asp?sortup=2", false, _
					"Exam-Passing", "ExamPassing.asp?sortup=2", true, _
					"Reports", "Reports.asp", false, _
					"Web Site Tools", "WebSite.asp", false, _
					"Site Admin", "SiteAdmin.asp", false)

	if Len (strBackUrl) = 0 then strBackUrl = "sortup=2"
	strSubMenu = CreateSubMenu ("� Back", "CourseQuestion.asp?" & strBackUrl, "Add new Answers", "CourseAddAnswer.asp?QuestionID=" & strQuestionID & "&BackUrl=" & Server.URLEncode(strBackUrl))

	strBreadCrumbsNav = CreateBreadCrumbsNav ("Exam Passing", "ExamPassing.asp", "Question", "CourseQuestion.asp?" & strBackUrl, "Edit question","")

	CreateAdminPage strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	if Err.Number <> 0 then exit sub
	objConnection.Close
end sub

Global "Main (objConnection)", true
%>

<!-- #include file="Includes/end.asp" -->
