<!-- #include file="Includes/begin.asp" -->

<%
sub Main (objConnection)

	strTemplate = "\Admin\main.tpl"
	strHeader = "Exam Passing"

	strMainMenu = CreateMainMenu ("Students", "Customers.asp?sortup=2", false, _
					"Orders", "Orders.asp?SortDown=3", false, _
					"Brokers", "Brokers.asp?sortup=2", false, _
					"Classes", "Classes.asp?sortup=2", false, _
					"Online Exams", "OnlineExams.asp?sortup=2", false, _
					"Exam-Passing", "ExamPassing.asp?sortup=2", true, _
					"Reports", "Reports.asp", false, _
					"Web Site Tools", "WebSite.asp", false)

	strBreadCrumbsNav = CreateBreadCrumbsNav ("Exam Passing", "")
	bBigLength = True

    strBodyContent = "<a href='PassingCourse.asp'>Exam Passings Courses</a><br><a href='CourseQuestion.asp'>Questions</a>"
    CreateAdminPage strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	if Err.Number <> 0 then exit sub
	objConnection.Close
end sub

Global "Main (objConnection)", true
%>

<!-- #include file="Includes/end.asp" -->
