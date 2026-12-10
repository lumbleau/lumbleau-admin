<!-- #include file="Includes/begin.asp" -->
<!-- #include file="../VNLibs/recordview.asp" -->
<!-- #include file="../VNLibs/recordview.jsp" -->
<!-- #include file="../VNLibs/stringconsts/recordview.asp" -->
<!-- #include file="../VNLibs/stringconsts/classes.asp" -->

<%
function CreateSarchForm (objConnection, strQuestionBody, strIsActive, strCategoryID, strPageSize, strQuestionNO)
	dim strResult, strCurrentURL
	strCurrentURL = Request.QueryString
	UpdateQueryString strCurrentURL, "QuestionBody", ""
	UpdateQueryString strCurrentURL, "IsActive", ""
	UpdateQueryString strCurrentURL, "QuestionNO", ""
	UpdateQueryString strCurrentURL, "CategoryID", ""
	UpdateQueryString strCurrentURL, "PageSize", ""
	if Len (strCurrentURL) > 0 then
		strCurrentURL = Request.ServerVariables ("SCRIPT_NAME") & "?" & strCurrentURL
	else
		strCurrentURL = Request.ServerVariables ("SCRIPT_NAME")
	end if
	strResult = CreateSearchForm (strCurrentURL, "post", "application/x-www-form-urlencoded", VN_STR_FORMS_ACTION_SEARCH, strPageSize, _
		CreateRow (CreateText ("QuestionBody", "Question", strQuestionBody, false, 0, 50)), _
		CreateRow (CreateSelect ("CategoryID", "Categories", CreateValuesList ("SELECT CategoryID, CategoryName FROM QuestionCategories  ORDER BY CategoryName ", "=All", objConnection), strCategoryID, false), CreateSelect ("IsActive", "Is Active", "=All&1=Yes&0=No", strIsActive, false), CreateText ("QuestionNO", "Question #", strQuestionNO, false, 5, 10)))
	CreateSarchForm = strResult
end function

sub Main (objConnection)
	dim strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	strTemplate = "\Admin\main.tpl"

	dim intPageSize, intAbsolutePage
	dim strOrderString, strSearchString
	RequestPageProperties intPageSize, intAbsolutePage, g_intDefaultPageSize, g_intMaxPageSize

	dim strAction
	strAction = Request ("action")
	dim strQuestionBody, strIsActive, strCategoryID, strQuestionNO

	if LCase (strAction) = "search" then
		strQuestionBody = Request ("QuestionBody")
		strIsActive = Request ("IsActive")
		strCategoryID = Request ("CategoryID")
		strQuestionNO = Request ("QuestionNO")
		strSearchString = CreateSearchString ("c.QuestionBody", strQuestionBody, "text_ex" ,_
										"c.IsActive", strIsActive, "bin" ,_
										"q.CategoryID", strCategoryID, "text" ,_
										"c.QuestionNO", strQuestionNO, "bin")
	else
		strSearchString = ""
	end if


	strOrderString = CreateOrderString (5)
	dim strSQL
	g_intMaxVariableLength = 50
	strSQL = "SELECT c.QuestionID, c.QuestionNo, c.QuestionBody as [Question], q.CategoryName as [Category Name]," & VarToLable ("c.IsActive", "[Is Active]", "1=Yes&0=No") & " FROM CourseQuestions c LEFT JOIN QuestionCategories q ON q.CategoryID = c.CategoryID" &_
		strSearchString & " " & strOrderString

	strBodyContent=CreateStandardRecordsView (objConnection, g_intMaxVariableLength, strSQL, intPageSize, intAbsolutePage, g_intPageInGroup, "CourseQuestion", rsEdit or rsDelete, "BackUrl=" & Server.URLEncode (CreateVariables ()))
	if Err.Number <> 0 then exit sub

	if LCase (strAction) = "search" then
		strBodyContent = CreateSarchForm (objConnection, strQuestionBody, strIsActive, strCategoryID, CStr(intPageSize), strQuestionNO) &_
			strBodyContent
		strSubMenu = CreateSubMenu ("� Back", "ExamPassing.asp", "View all Questions", "CourseQuestion.asp?sortup=2", "Add a new Question", "CourseQuestionAdd.asp?BackUrl=" & Server.URLEncode (CreateVariables ()))
	else
		strSubMenu = CreateSubMenu ("� Back", "ExamPassing.asp", "Search Questions ", "CourseQuestion.asp?action=search&sortup=2#search", "Add a new Question", "CourseQuestionAdd.asp?BackUrl=" & Server.URLEncode (CreateVariables ()))
	end if


	strHeader = "Question"

	strMainMenu = CreateMainMenu ("Students", "Customers.asp?sortup=2", false, _
					"Orders", "Orders.asp?SortDown=3", false, _
					"Brokers", "Brokers.asp?sortup=2", false, _
					"Classes", "Classes.asp?sortup=2", false, _
					"Online Exams", "OnlineExams.asp?sortup=2", false, _
					"Exam-Passing", "ExamPassing.asp?sortup=2", true, _
					"Reports", "Reports.asp", false, _
					"Web Site Tools", "WebSite.asp", false, _
					"Site Admin", "SiteAdmin.asp", false)

	strBreadCrumbsNav = CreateBreadCrumbsNav ("Exam Passing", "ExamPassing.asp", "Questions", "")
	bBigLength = true

	CreateAdminPage strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	if Err.Number <> 0 then exit sub
	objConnection.Close
end sub

Global "Main (objConnection)", true
%>

<!-- #include file="Includes/end.asp" -->