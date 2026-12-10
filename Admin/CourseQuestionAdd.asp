<!-- #include file="Includes/begin.asp" -->
<!-- #include file="Includes/ExamPassing.asp" -->
<!-- #include file="../VNLibs/recordview.asp" -->
<!-- #include file="../VNLibs/recordview.jsp" -->
<!-- #include file="../VNLibs/stringconsts/recordview.asp" -->
<!-- #include file="../VNLibs/stringconsts/classes.asp" -->

<%
function CreateAddForm (objConnection, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
	dim strResult, strQuestionID
	strQuestionID = GenerateUID ("Q")
	strResult = CreateForm ("CourseQuestionAdd.asp?action=add&BackUrl=" & Server.URLEncode (Request ("BackUrl")), "post", "application/x-www-form-urlencoded", VN_STR_FORMS_ACTION_ADD, _
		CreateRow (CreateText ("QuestionNO", "Question #", strQuestionNO, true, 5, 10), CreateSelect ("LicenseState", "License State", "All=All&" & GetSystemValue (objConnection, VN_STR_STATES_ID), strLicenseState, true), CreateSelect ("IsActive", "Is Active", "=Select one&1=Yes&0=No", strIsActive, true), CreateSelect ("CategoryID", "Categories", CreateValuesList ("SELECT CategoryID, CategoryName FROM QuestionCategories  ORDER BY CategoryName ", "=Select one", objConnection), strCategoryID, false)) ,_
		CreateRow (CreateTextArea ("QuestionBody", "Question", strQuestionBody, true, 40)),_
		CreateRow (CreateTextArea ("TextbookReference", "Text book Reference", strTextbookReference, false, 40)),_
		CreateRow (CreateTextArea ("Rationale", "Rationale", strRationale, false, 40), CreateHidden ("QuestionID", strQuestionID)))
	CreateAddForm = strResult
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
		if ValidateLogin (objConnection, strLogin, "") then
			strResult = strResult & FillTemplate (VN_STR_USERS_LOGIN_ALREADY_EXISTS, "Title=" & strLogin, "Message=" & VN_STR_VARIABLES_EMPTY_VALUE)
		end if
	end if
	RequestVariables = strResult
end function

'===================================================================================================
'	Main Function
'===================================================================================================
sub Main (objConnection)
	dim strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	strTemplate = "\Admin\main.tpl"

	dim strAction, intResult, strErrorMessage, strBackUrl
	intResult = VN_INT_OK
	strAction = Request ("action")
	strBackUrl = Request("BackUrl")
'		strBackUrl = Server.URLEncode(Request("BackUrl"))
	strErrorMessage = ""
	dim  strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO
	strQuestionID = Request("QuestionID")

	select case strAction
		case "add"
			strErrorMessage = RequestVariables (objConnection, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
			if Len (strErrorMessage) = 0 then
				intResult = QuestionAdd (objConnection, strQuestionID, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
				if Err.Number <> 0 then exit sub
			end if
	end select

	If (Len(strBackUrl)) = 0 Then
		strBackUrl = "sortup=2"
	End If
	select case intResult
		case VN_INT_OK, VN_INT_CAN_NOT_ADD
			bBigLength = true
			strSubMenu = CreateSubMenu ("� Back", "CourseQuestion.asp?" & strBackUrl)
			strBodyContent = CreateErrorMessage (strErrorMessage) &_
				CreateAddForm (objConnection, strCategoryID, strQuestionBody, strTextbookReference, strRationale, strLicenseState, strIsActive, strQuestionNO)
		case VN_INT_ADD
			bBigLength = false
			strSubMenu = CreateSubMenu ("� Back", "CourseQuestion.asp?" & strBackUrl, "Edit Question", "CourseQuestionEdit.asp?QuestionID=" & strQuestionID & "&BackUrl=" & Server.URLEncode (strBackUrl))
			strBodyContent = CreateMessage (VN_STR_DATABASE_RECORD_WAS_ADDED)
		case else
			bBigLength = true
			strSubMenu = CreateSubMenu ("� Back", "CourseQuestion.asp?" & srrBackUrl)
			strBodyContent = CreateErrorMessage (VN_STR_UNKNOWN_ERROR)
	end select

	strBreadCrumbsNav = ""
	strHeader = "Add a new Question"

	strMainMenu = CreateMainMenu ("Students", "Customers.asp?sortup=2", false, _
					"Orders", "Orders.asp?SortDown=3", false, _
					"Brokers", "Brokers.asp?sortup=2", false, _
					"Classes", "Classes.asp?sortup=2", false, _
					"Online Exams", "OnlineExams.asp?sortup=2", false, _
					"Exam-Passing", "ExamPassing.asp?sortup=2", true, _
					"Reports", "Reports.asp", false, _
					"Web Site Tools", "WebSite.asp", false, _
					"Site Admin", "SiteAdmin.asp", false)

	strBreadCrumbsNav = CreateBreadCrumbsNav ("Exam Passing", "ExamPassing.asp", "Question", "CourseQuestion.asp?" & strBackUrl, "Add new Question to Exam Passing","")

	CreateAdminPage strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	if Err.Number <> 0 then exit sub
	objConnection.Close
end sub

Global "Main (objConnection)", true
%>

<!-- #include file="Includes/end.asp" -->