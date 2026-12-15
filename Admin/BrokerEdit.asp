<!-- #include file="Includes/begin.asp" -->
<!-- #include file="Includes/Brokers.asp" -->
<!-- #include file="Includes/brokertabs.asp" -->
<!-- #include file="../Broker/Includes/brokerproducts.asp" -->
<!-- #include file="Includes/brokertabpages.asp" -->
<!-- #include file="Includes/brokerpricestab.asp" -->
<!-- #include file="../VNLibs/recordview.asp" -->
<!-- #include file="../VNLibs/recordview.jsp" -->
<!-- #include file="../VNLibs/stringconsts/recordview.asp" -->

<%
Function CreateEditForm(objConnection, strUserID, strPassword, strFirstName, strLastName, strEMail, strIsActive, strPhone, strCity, strZipCode, strStateID, strAddress1, strAddress2, strCompany, strFax, strNotes, strBalance)

    strResult = CreateForm("BrokerEdit.asp?action=edit&BackUrl=" & Server.URLEncode(Request("BackUrl")), "post", "application/x-www-form-urlencoded", VN_STR_FORMS_ACTION_EDIT, _
        CreateRow(CreateText("EMail", "EMail", strEMail, True, 200, 250), CreateText("Password", "Password", strPassword, True, 10, 20), CreateSelect("IsActive", "Is Active", "1=Yes&0=No", strIsActive, True)), _
        CreateRow(CreateText("FirstName", "First Name", strFirstName, True, 10, 25), CreateText("LastName", "Last Name", strLastName, True, 10, 25)), _
        CreateRow(CreateText("Company", "Company", strCompany, False, 20, 50)), _
        CreateRow(CreateText("Address1", "Address #1", strAddress1, True, 20, 50), CreateText("Address2", "Address #2", strAddress2, False, 20, 50)), _
        CreateRow(CreateText("City", "City", strCity, True, 10, 30), CreateSelect("StateID", "State", "" & GetSystemValue(objConnection, VN_STR_STATES_ID), strStateID, True), CreateText("ZipCode", "Zip Code", strZipCode, True, 10, 12)), _
        CreateRow(CreateText("Phone", "Phone", strPhone, True, 10, 20), CreateText("Fax", "Fax", strFax, False, 10, 20)), _
        CreateRow(CreateTextArea("Notes", "Notes", strNotes, False, 40)), _
        CreateRow("<b>Balance:</b> $" & FormatNumber(strBalance, 2) & " <br><a href=""BrokerBalanceEdit.asp?UserID=" & strUserID & "&BackUrl=" & Server.URLEncode(Session("BackURL")) & """>Balance Change</a> | <a href=""BrokerBalanceEdit.asp?action=history&UserID=" & strUserID & "&BackUrl=" & Server.URLEncode(Session("BackURL")) & """>View History</a>" & CreateHidden("Balance", strBalance), CreateHidden("UserID", strUserID))) &_
                    "<form action=""BrokerNew.asp"" method=""post"" enctype=""application/x-www-form-urlencoded""><input type=""Submit"" value=""Copy to New"">" & CreateHidden ("Password", strPassword) & CreateHidden ("FirstName", strFirstName) & CreateHidden ("LastName", strLastName) & CreateHidden ("IsActive", strIsActive) & CreateHidden ("Address1", strAddress1) & CreateHidden ("Address2", strAddress2) & CreateHidden ("City", strCity) & CreateHidden ("StateID", strStateID) & CreateHidden ("ZipCode", strZipCode) & CreateHidden ("EMail", strEMail) & CreateHidden("Company", strCompany) & CreateHidden ("Phone", strPhone) & CreateHidden ("Fax", strFax) & CreateHidden ("Notes", strNotes) & CreateHidden ("Balance", strBalance) & "</form>"
	CreateEditForm = strResult
End Function

Function RequestVariables(objConnection, strUserID, strPassword, strFirstName, strLastName, strEMail, strIsActive, strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, strFax, strNotes, strCompany, strBalance)

    strResult = RequestVariableEx("UserID", "UserID", strUserID, VN_INT_VARIABLES_NAME, 24, 24, True)
    strResult = strResult & RequestVariableEx("Password", "Password", strPassword, VN_INT_VARIABLES_NAME, 6, 20, True)
    strResult = strResult & RequestVariableEx("IsActive", "Is Active", strIsActive, VN_INT_VARIABLES_NUMBER, 0, 1, True)
    strResult = strResult & RequestVariableEx("FirstName", "First Name", strFirstName, VN_INT_VARIABLES_STRING, null, 25, True)
    strResult = strResult & RequestVariableEx("LastName", "Last Name", strLastName, VN_INT_VARIABLES_STRING, null, 25, True)
    strResult = strResult & RequestVariableEx("Email", "E-Mail", strEMail, VN_INT_VARIABLES_STRING, null, 100, True)
    strResult = strResult & RequestVariableEx("Company", "Company", strCompany, VN_INT_VARIABLES_STRING, null, 50, False)
    strResult = strResult & RequestVariableEx("Address1", "Address #1", strAddress1, VN_INT_VARIABLES_STRING, null, 50, True)
    strResult = strResult & RequestVariableEx("Address2", "Address #2", strAddress2, VN_INT_VARIABLES_STRING, null, 50, False)
    strResult = strResult & RequestVariableEx("City", "City", strCity, VN_INT_VARIABLES_STRING, 1, 30, True)
    strResult = strResult & RequestVariableEx("StateID", "State", strStateID, VN_INT_VARIABLES_STRING, null, 2, True)
    strResult = strResult & RequestVariableEx("ZipCode", "Zip Code", strZipCode, VN_INT_VARIABLES_STRING, null, 12, True)
    strResult = strResult & RequestVariableEx("Phone", "Phone", strPhone, VN_INT_VARIABLES_STRING, null, 20, True)
    strResult = strResult & RequestVariableEx("Fax", "Fax", strFax, VN_INT_VARIABLES_STRING, null, 20, False)
    strResult = strResult & RequestVariableEx("Notes", "Notes", strNotes, VN_INT_VARIABLES_STRING, null, 8000, False)
    strResult = strResult & RequestVariableEx("Balance", "Balance", strBalance, VN_INT_VARIABLES_NUMBER, null, null, True)
    If Len(strResult) = 0 Then
        If ValidateLogin(objConnection, strEMail, strUserID) Then
            strResult = strResult & FillTemplate(VN_STR_USERS_LOGIN_ALREADY_EXISTS, "Title=" & strEMail, "Message=" & VN_STR_VARIABLES_EMPTY_VALUE)
        End If
    End If
    RequestVariables = strResult

End Function

Sub Main (objConnection)

	'Products / Prices tabs run inside this page so they share its admin login
	Select Case LCase(Request.QueryString("view"))
		Case "products"
			BT_ProductsTab objConnection
			If objConnection.State = adStateOpen Then objConnection.Close
			Exit Sub
		Case "prices"
			BT_PricesTab objConnection
			If objConnection.State = adStateOpen Then objConnection.Close
			Exit Sub
	End Select

	strTemplate = "\Admin\main.tpl"
	intResult = VN_INT_OK
	strAction = Request ("action")
	strBackUrl = Request("BackUrl")
	Session("BackURL") = strBackUrl
    strErrorMessage = ""

    Select case strAction
		case "edit"
            strErrorMessage = RequestVariables(objConnection, strUserID, strPassword, strFirstName, strLastName, strEMail, strIsActive, strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, strFax, strNotes, strCompany, strBalance)

            If Len (strErrorMessage) = 0 Then
                intResult = BrokerSet(objConnection, strUserID, strEMail, strPassword, strFirstName, strLastName, strEMail, strIsActive, strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, strFax, strNotes, strCompany, strBalance)
                If Err.Number <> 0 then exit sub
			end if
		case else

			strUserID = Request ("UserID")

            intResult = BrokerGet(objConnection, strUserID, strEMail, strPassword, strFirstName, strLastName, strEMail, strIsActive, strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, strFax, strNotes, strCompany, strBalance)

            If Err.Number <> 0 then exit sub
			if Len (strBalance) = 0 then strBalance = "0"
	end select

	select case intResult
		case VN_INT_OK, VN_INT_GET, VN_INT_SET
			bBigLength = true
			if intResult = VN_INT_SET then
				strBodyContent = CreateMessage (VN_STR_DATABASE_RECORD_WAS_UPDATED) &_
					CreateEditForm(objConnection, strUserID, strPassword, strFirstName, strLastName, strEMail, strIsActive, strPhone, strCity, strZipCode, strStateID, strAddress1, strAddress2, strCompany, strFax, strNotes, strBalance)
            Else
				strBodyContent = CreateErrorMessage (strErrorMessage) &_
					CreateEditForm(objConnection, strUserID, strPassword, strFirstName, strLastName, strEMail, strIsActive, strPhone, strCity, strZipCode, strStateID, strAddress1, strAddress2, strCompany, strFax, strNotes, strBalance)
            End if
		case VN_INT_RECORD_NOT_FOUND
			bBigLength = false
			strCustomerName = VN_STR_UNKNOWN
			strBodyContent = CreateMessage (VN_STR_DATABASE_RECORD_NOT_FOUND)
		case else
			bBigLength = false
			strCustomerName = VN_STR_UNKNOWN
			strBodyContent = CreateErrorMessage (VN_STR_UNKNOWN_ERROR)
	end select

	RequestPageProperties intPageSize, intAbsolutePage, g_intDefaultPageSize, g_intMaxPageSize
	strSearchString = " WHERE o.UserID =" & StrToDB(strUserID)
	strOrderString = CreateOrderString (6)
	if Len (strOrderString) = 1 then strOrderString = " ORDER BY 3 DESC"
	strSQL = "SELECT o.OrderID, o.OrderID as [Order ID], o.[Date], o.Amount, " & VarToLable ("o.IsSuccessful", "[Successful]", "1=Yes&0=No") & ", o.Processed, (SELECT COUNT (so.OrderID) FROM Orders so WHERE so.BrokerOrderID = o.OrderID) AS Students FROM BrokerOrders o " &_
			strSearchString & " " & strOrderString
	strBodyContent = strBodyContent &_
			"<br><br><b>Orders:</b><br>" &_
			CreateStandardRecordsView (objConnection, g_intMaxVariableLength, strSQL, null, intAbsolutePage, g_intPageInGroup, "BrokerOrder", rsEdit or rsDelete, "UserID=" & strUserID & "&BackUrl=" & Server.URLEncode(strBackUrl))
	if Err.Number <> 0 then exit sub

	strBreadCrumbsNav = ""
	strHeader = "Edit Broker"
    strMainMenu = CreateMainMenu("Students", "Customers.asp?sortup=2", False, _
                    "Orders", "Orders.asp?SortDown=3", False, _
                    "Brokers", "Brokers.asp?sortup=2", True, _
                    "Classes", "Classes.asp?sortup=2", False, _
                    "Online Exams", "OnlineExams.asp?sortup=2", False, _
                    "Exam-Passing", "ExamPassing.asp?sortup=2", False, _
                    "Reports", "Reports.asp", False, _
                    "Web Site Tools", "WebSite.asp", False)

    'Sub-tabs: Back | Broker Details | View / Edit Packages | Products | Prices | View Broker
    strSubMenu = BrokerSubMenu(strUserID, strEMail, strPassword, strBackUrl)
		
	strBreadCrumbsNav = CreateBreadCrumbsNav ("Brokers", "Brokers.asp?sortup=2", "Edit Broker", "")

	CreateAdminPage strTemplate, strBreadCrumbsNav, strBodyContent, strHeader, strMainMenu, strSubMenu, bBigLength
	if Err.Number <> 0 then exit sub
	objConnection.Close
end sub
	
Global "Main (objConnection)", true
%>

<!-- #include file="Includes/end.asp" -->