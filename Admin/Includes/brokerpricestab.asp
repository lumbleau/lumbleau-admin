<%
'==========================================================================
' Prices tab on Edit Broker (master admin) - same layout as the Products tab.
'
'   BrokerEdit.asp?view=prices&UserID=<id>                 view this broker's prices
'   BrokerEdit.asp?view=prices&UserID=<id>&mode=edit       edit them
'   ...&scope=default                                      default prices for ALL brokers
'
' Items, names and sections come from BP_Catalog() in
' ../Broker/Includes/brokerproducts.asp - the same list the Products tab shows,
' so a product added there shows up here automatically.
'
' Price the broker is charged:  broker's own price > default ('*') > built-in
'   Blank field         = no override (falls back one level)
'   Same as fallback    = not stored, so the broker follows future default changes
'
' Stored in table BrokerPrices (Broker/admin/BrokerPrices.sql), the same table
' /Broker/admin/Prices.asp uses. Broker/Includes/BrokerPricing.asp applies
' them (BK_BrokerPrice in BK_ItemPrice) for the order wizard and Order.asp.
'==========================================================================

Const BTP_DEFAULT_ID = "*"

' Built-in prices = what the broker portal charges when no price is set here.
' Same rule as BK_ItemPrice in Broker/Includes/BrokerPricing.asp (used by the
' order wizard and Order.asp):
'   textbook                -> sp_RetrieveTextbookPrices price (+ USPS shipping)
'   "Continuing Education"  -> sp_RetrieveClassPrices, else Classes.ClassPrice, else Basket.asp price
'   "...-Individual", "Salesperson College Equivalent Courses",
'   "Broker Exam Passing Course - Package" -> sp_RetrieveClassPrices
'   anything else (a course inside a package) -> $0
'   rounded to whole dollars
' Item IDs, class names and book titles are read from the live
' Broker/Includes/Basket.asp (PackagesInitial).
Dim g_BTP_BasketStatus		' "ok" | "missing" | "nofix"  (set by BTP_BuiltInPrices)
Dim g_BTP_Shipping			' PackageID -> USPS shipping per student (textbooks)

Function BTP_ReadFile(strVirtualPath)
	Dim objFSO, strPath, objFile
	BTP_ReadFile = ""
	On Error Resume Next
	strPath = Server.MapPath(strVirtualPath)
	Set objFSO = Server.CreateObject("Scripting.FileSystemObject")
	If Err.Number = 0 Then
		If objFSO.FileExists(strPath) Then
			Set objFile = objFSO.OpenTextFile(strPath, 1)
			BTP_ReadFile = objFile.ReadAll
			objFile.Close
		End If
	End If
	Err.Clear
	On Error GoTo 0
End Function

' PackageID -> Array(ClassName, BookTitle, ClassID, Basket.asp price) for every
' objPackages.Add line in Basket.asp that isn't commented out.
Function BTP_ParsePackages(strText)
	Dim d, objRE, strLine, objM
	Set d = CreateObject("Scripting.Dictionary")
	Set objRE = New RegExp
	objRE.IgnoreCase = True
	objRE.Pattern = "^\s*objPackages\.Add\s+""([^""]+)""\s*,\s*""[^""]*?Price=(?:""\s*&\s*Format(?:Number|Currency)\s*\(\s*([0-9.]+)|([0-9.]+))"
	For Each strLine In Split(Replace(strText, vbCr, ""), vbLf)
		If objRE.Test(strLine) Then
			Set objM = objRE.Execute(strLine)(0)
			d(objM.SubMatches(0)) = Array(BTP_Param(strLine, "ClassName"), BTP_Param(strLine, "BookTitle"), BTP_Param(strLine, "ClassID"), objM.SubMatches(1) & objM.SubMatches(2))
		End If
	Next
	Set BTP_ParsePackages = d
End Function

' Value of Name=... inside a Basket.asp line (up to the next & or ")
Function BTP_Param(strLine, strName)
	Dim objRE, objMs
	BTP_Param = ""
	Set objRE = New RegExp
	objRE.Pattern = "[""&]" & strName & "=([^&""]*)"
	Set objMs = objRE.Execute(strLine)
	If objMs.Count > 0 Then BTP_Param = objMs(0).SubMatches(0)
End Function

' Whole dollars, as BK_Whole does
Function BTP_Whole(v)
	BTP_Whole = 0
	If IsNull(v) Or IsEmpty(v) Then Exit Function
	v = Replace(Replace(v & "", "$", ""), ",", "")
	If Len(v) = 0 Or Not IsNumeric(v) Then Exit Function
	BTP_Whole = CDbl(FormatNumber(CDbl(v), 0, -1, 0, 0))
End Function

' Runs a price stored procedure; returns name -> value (or Nothing on error)
Function BTP_StoredPrices(objConnection, strProc, strKeyField, blnGomer)
	Dim d, cmd, rs
	Set d = CreateObject("Scripting.Dictionary")
	On Error Resume Next
	Err.Clear
	Set cmd = Server.CreateObject("ADODB.Command")
	Set cmd.ActiveConnection = objConnection
	cmd.CommandText = strProc
	cmd.CommandType = 4	' adCmdStoredProc
	If strProc = "sp_RetrieveClassPrices" Then cmd.Parameters.Append cmd.CreateParameter("@Gomer", 11, 1, 1, blnGomer)
	Set rs = cmd.Execute()
	If Err.Number = 0 Then
		Do Until rs.EOF
			If strProc = "sp_RetrieveClassPrices" Then
				d(rs("ClassName").Value & "") = rs("ClassPrice").Value
			Else
				d(rs("Title").Value & "") = Array(rs("Price").Value, rs("USPSShipping").Value)
			End If
			rs.MoveNext
			If Err.Number <> 0 Then Exit Do
		Loop
	End If
	Set rs = Nothing
	Set cmd = Nothing
	Err.Clear
	On Error GoTo 0
	Set BTP_StoredPrices = d
End Function

Function BTP_BuiltInPrices(objConnection, strBrokerID)
	Dim d, strBasket, objPk, k, a, b, strName, objClass, objBook, blnGomer, objRS, dbl
	Set d = CreateObject("Scripting.Dictionary")
	Set g_BTP_Shipping = CreateObject("Scripting.Dictionary")
	strBasket = BTP_ReadFile("/Broker/Includes/Basket.asp")
	If Len(strBasket) = 0 Then
		g_BTP_BasketStatus = "missing"
		Set BTP_BuiltInPrices = d
		Exit Function
	End If
	If InStr(1, BTP_ReadFile("/Broker/Includes/BrokerPricing.asp"), "BK_BrokerPrice(", vbTextCompare) > 0 Then
		g_BTP_BasketStatus = "ok"
	Else
		g_BTP_BasketStatus = "nofix"
	End If

	blnGomer = False
	If Len(g_GomerBroker & "") > 0 Then blnGomer = (strBrokerID = g_GomerBroker & "")
	Set objClass = BTP_StoredPrices(objConnection, "sp_RetrieveClassPrices", "ClassName", blnGomer)
	Set objBook = BTP_StoredPrices(objConnection, "sp_RetrieveTextbookPrices", "Title", False)
	Set objPk = BTP_ParsePackages(strBasket)

	For Each k In objPk.Keys
		a = objPk(k)
		strName = a(0)
		If strName = "Broker Exam Passing Course" Then strName = "Broker Exam Passing Course - Package"
		dbl = 0
		If Len(strName) = 0 Then
			If objBook.Exists(a(1)) Then
				b = objBook.Item(a(1))
				dbl = BTP_Whole(b(0))
				g_BTP_Shipping(k) = BTP_Whole(b(1))
			End If
		ElseIf strName = "Continuing Education" Then
			If objClass.Exists(strName) Then dbl = BTP_Whole(objClass(strName))
			If dbl = 0 And Len(a(2)) > 0 Then
				Set objRS = RecordSetOpen(objConnection, "SELECT ClassPrice FROM Classes WHERE ClassID = " & StrToDB(a(2)), "", "", "", "")
				If Not objRS.EOF Then dbl = BTP_Whole(objRS("ClassPrice"))
				objRS.Close
			End If
			If dbl = 0 Then dbl = BTP_Whole(a(3))
		ElseIf InStr(strName, "-Individual") > 0 Or strName = "Salesperson College Equivalent Courses" Or strName = "Broker Exam Passing Course - Package" Then
			If objClass.Exists(strName) Then dbl = BTP_Whole(objClass(strName))
		End If
		d(k) = dbl
	Next
	Set BTP_BuiltInPrices = d
End Function

Function BTP_H(s)
	BTP_H = Server.HTMLEncode(s & "")
End Function

Function BTP_Plain(dbl)
	BTP_Plain = FormatNumber(dbl, 2, -1, 0, 0)
End Function

Function BTP_Money(dbl)
	BTP_Money = "$" & FormatNumber(dbl, 2, -1, 0, -1)
End Function

Function BTP_IIf(b, a, c)
	If b Then BTP_IIf = a Else BTP_IIf = c
End Function

Function BTP_ParsePrice(strValue, dblOut)
	Dim s
	BTP_ParsePrice = False
	s = Trim(Replace(Replace(strValue & "", "$", ""), ",", ""))
	If Len(s) = 0 Or Not IsNumeric(s) Then Exit Function
	dblOut = Round(CDbl(s), 2)
	If dblOut < 0 Or dblOut > 10000 Then Exit Function
	BTP_ParsePrice = True
End Function

Function BTP_TableExists(objConnection)
	Dim objRS
	Set objRS = RecordSetOpen(objConnection, "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'BrokerPrices'", "", "", "", "")
	BTP_TableExists = (CLng(objRS(0)) > 0)
	objRS.Close
	Set objRS = Nothing
End Function

Function BTP_LoadPrices(objConnection, strBrokerID)
	Dim d, objRS
	Set d = CreateObject("Scripting.Dictionary")
	Set objRS = RecordSetOpen(objConnection, "SELECT PackageID, Price FROM BrokerPrices WHERE BrokerID = " & StrToDB(strBrokerID), "", "", "", "")
	Do While Not objRS.EOF
		d(Var2Str(objRS("PackageID"))) = CDbl(objRS("Price"))
		objRS.MoveNext
	Loop
	objRS.Close
	Set objRS = Nothing
	Set BTP_LoadPrices = d
End Function

' Form token so a link on another site can't change prices.
Function BTP_Token()
	If Len(Session("BTP_Token") & "") = 0 Then
		Randomize
		Session("BTP_Token") = CStr(Int(Rnd * 1000000000)) & CStr(Int(Rnd * 1000000000))
	End If
	BTP_Token = Session("BTP_Token")
End Function

Function BTP_TokenOK()
	BTP_TokenOK = (Len(Session("BTP_Token") & "") > 0 And Request.Form("Token") & "" = Session("BTP_Token") & "")
End Function

Function BTP_UpdatedBy()
	If Len(Session("UserID") & "") = 24 Then BTP_UpdatedBy = StrToDB(Session("UserID") & "") Else BTP_UpdatedBy = "NULL"
End Function

' Price this item falls back to when this scope has no price of its own.
' Returns False if there is nothing to fall back to (no built-in, no default).
Function BTP_Inherited(blnDefault, objBase, objDefaults, k, dblOut)
	BTP_Inherited = True
	If Not blnDefault And objDefaults.Exists(k) Then
		dblOut = objDefaults(k)
	ElseIf objBase.Exists(k) Then
		dblOut = objBase(k)
	Else
		dblOut = 0
		BTP_Inherited = False
	End If
End Function

Sub BT_PricesTab(objConnection)
	Dim strUserID, strBackUrl, blnDefault, blnEdit, strScopeID, strBaseUrl, strSelfUrl, strViewUrl, strEditUrl, strDefaultUrl, strBrokerUrl
	Dim strEMail, strPassword, strFirstName, strLastName, strIsActive, strAddress1, strAddress2
	Dim strCity, strStateID, strZipCode, strPhone, strFax, strNotes, strCompany, strBalance, intResult
	Dim objBase, objDefaults, objOwn, objVisible, row, k, dblInherited, blnHasInherited, dblNew, strInput, strBatch
	Dim strDo, strErrors, strMessage, s, strGroup, strValue, intChanged, strName, strSource, strHidden
	Dim strMainMenu, strSubMenu, strBreadCrumbsNav

	strUserID = Request("UserID") & ""
	strBackUrl = Request("BackUrl") & ""
	blnDefault = (LCase(Request("scope") & "") = "default")
	blnEdit = (LCase(Request("mode") & "") = "edit")
	If blnDefault Then strScopeID = BTP_DEFAULT_ID Else strScopeID = strUserID

	strBrokerUrl = "BrokerEdit.asp?view=prices&UserID=" & Server.URLEncode(strUserID) & "&BackUrl=" & Server.URLEncode(strBackUrl)
	strDefaultUrl = strBrokerUrl & "&scope=default"
	strBaseUrl = BTP_IIf(blnDefault, strDefaultUrl, strBrokerUrl)
	strViewUrl = strBaseUrl
	strEditUrl = strBaseUrl & "&mode=edit"

	intResult = BrokerGet(objConnection, strUserID, strEMail, strPassword, strFirstName, strLastName, strEMail, strIsActive, strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, strFax, strNotes, strCompany, strBalance)

	' ---- Page frame: same as the Products tab ------------------------------
	' If your Products tab builds its menus / breadcrumbs differently, copy those
	' three lines from BT_ProductsTab in brokertabpages.asp over these.
	strMainMenu = CreateMainMenu("Students", "Customers.asp?sortup=2", False, _
		"Orders", "Orders.asp?SortDown=3", False, _
		"Brokers", "Brokers.asp?sortup=2", True, _
		"Classes", "Classes.asp?sortup=2", False, _
		"Online Exams", "OnlineExams.asp?sortup=2", False, _
		"Exam-Passing", "ExamPassing.asp?sortup=2", False, _
		"Reports", "Reports.asp", False, _
		"Web Site Tools", "WebSite.asp", False)
	strSubMenu = BrokerSubMenu(strUserID, strEMail, strPassword, strBackUrl)
	strBreadCrumbsNav = CreateBreadCrumbsNav("Brokers", "Brokers.asp?sortup=2", "Edit Broker", "")

	If Len(strUserID) <> 24 Or (intResult <> VN_INT_OK And intResult <> VN_INT_GET) Then
		CreateAdminPage "\Admin\main.tpl", strBreadCrumbsNav, CreateMessage(VN_STR_DATABASE_RECORD_NOT_FOUND), "Edit Broker: Prices", strMainMenu, strSubMenu, False
		Exit Sub
	End If
	If Not BTP_TableExists(objConnection) Then
		CreateAdminPage "\Admin\main.tpl", strBreadCrumbsNav, CreateErrorMessage( _
			"The BrokerPrices table doesn't exist yet. Run Broker/admin/BrokerPrices.sql on the database once, then come back. " & _
			"Until then every broker pays the built-in prices."), "Edit Broker: Prices", strMainMenu, strSubMenu, False
		Exit Sub
	End If

	Set objBase = BTP_BuiltInPrices(objConnection, strUserID)
	Set objDefaults = BTP_LoadPrices(objConnection, BTP_DEFAULT_ID)
	If blnDefault Then Set objOwn = objDefaults Else Set objOwn = BTP_LoadPrices(objConnection, strUserID)
	Set objVisible = BP_LoadSettings(objConnection, strUserID)

	strDo = LCase(Request.Form("do") & "")
	strErrors = ""
	strMessage = ""

	' ---- Save ---------------------------------------------------------------
	If strDo = "save" And UCase(Request.ServerVariables("REQUEST_METHOD")) = "POST" Then
		If Not BTP_TokenOK() Then
			strErrors = "<li>Your session expired. Please try again.</li>"
		Else
			strBatch = ""
			For Each row In BP_Catalog()
				k = row(0)
				blnHasInherited = BTP_Inherited(blnDefault, objBase, objDefaults, k, dblInherited)
				strInput = Request.Form("p_" & k) & ""
				If Len(Trim(strInput)) = 0 Then
					strBatch = strBatch & "DELETE FROM BrokerPrices WHERE BrokerID = " & StrToDB(strScopeID) & " AND PackageID = " & StrToDB(k) & ";" & vbCrLf
				ElseIf BTP_ParsePrice(strInput, dblNew) Then
					If blnHasInherited And Round(dblNew, 2) = Round(dblInherited, 2) Then
						strBatch = strBatch & "DELETE FROM BrokerPrices WHERE BrokerID = " & StrToDB(strScopeID) & " AND PackageID = " & StrToDB(k) & ";" & vbCrLf
					Else
						strBatch = strBatch & _
							"UPDATE BrokerPrices SET Price = " & BTP_Plain(dblNew) & ", UpdatedDate = GETDATE(), UpdatedBy = " & BTP_UpdatedBy() & _
							" WHERE BrokerID = " & StrToDB(strScopeID) & " AND PackageID = " & StrToDB(k) & ";" & vbCrLf & _
							"IF @@ROWCOUNT = 0 INSERT INTO BrokerPrices (BrokerID, PackageID, Price, UpdatedBy) VALUES (" & _
							StrToDB(strScopeID) & ", " & StrToDB(k) & ", " & BTP_Plain(dblNew) & ", " & BTP_UpdatedBy() & ");" & vbCrLf
					End If
				Else
					strErrors = strErrors & "<li>" & BTP_H(row(2)) & ": &ldquo;" & BTP_H(strInput) & "&rdquo; is not a price between $0 and $10,000.</li>"
				End If
			Next

			If Len(strErrors) = 0 And Len(strBatch) > 0 Then
				On Error Resume Next
				Err.Clear
				objConnection.Execute "SET NOCOUNT ON; SET XACT_ABORT ON; BEGIN TRANSACTION;" & vbCrLf & strBatch & "COMMIT TRANSACTION;"
				If Err.Number <> 0 Then strErrors = "<li>The prices could not be saved: " & BTP_H(Err.Description) & "</li>"
				Err.Clear
				On Error GoTo 0
			End If
			If Len(strErrors) = 0 Then
				strMessage = "Prices saved. They apply to " & BTP_IIf(blnDefault, "every broker's", "this broker's") & " next order."
				blnEdit = False
			End If
		End If
		If Len(strErrors) > 0 Then blnEdit = True
	End If

	' ---- Remove all custom prices for this scope ----------------------------
	If strDo = "reset" And UCase(Request.ServerVariables("REQUEST_METHOD")) = "POST" Then
		If BTP_TokenOK() Then
			On Error Resume Next
			Err.Clear
			objConnection.Execute "DELETE FROM BrokerPrices WHERE BrokerID = " & StrToDB(strScopeID)
			If Err.Number <> 0 Then strErrors = "<li>Could not remove prices: " & BTP_H(Err.Description) & "</li>" Else strMessage = "All custom prices removed."
			Err.Clear
			On Error GoTo 0
		Else
			strErrors = "<li>Your session expired. Please try again.</li>"
		End If
		blnEdit = False
	End If

	If Len(strMessage) > 0 Then
		Set objDefaults = BTP_LoadPrices(objConnection, BTP_DEFAULT_ID)
		If blnDefault Then Set objOwn = objDefaults Else Set objOwn = BTP_LoadPrices(objConnection, strUserID)
	End If

	' ---- Body ---------------------------------------------------------------
	strName = BTP_H(strFirstName & " " & strLastName)
	If Len(strCompany) > 0 Then strName = strName & " &mdash; " & BTP_H(strCompany)

	s = "<style>" & _
		".btp td{padding:3px 6px;vertical-align:middle}" & _
		".btp .grp td{padding-top:16px;font-weight:bold}" & _
		".btp .grp a{font-weight:normal}" & _
		".btp .id,.btp .src,.btp .hid{color:#888}" & _
		".btp .num{text-align:right;white-space:nowrap}" & _
		".btp .own{font-weight:bold}" & _
		".btp input.p{width:80px;text-align:right}" & _
		".btp-bar{margin:14px 0}" & _
		"</style>"

	If Len(strMessage) > 0 Then s = s & CreateMessage(strMessage)
	If Len(strErrors) > 0 Then s = s & CreateErrorMessage("<b>Nothing was saved.</b><ul>" & strErrors & "</ul>")
	If g_BTP_BasketStatus = "missing" Then
		s = s & CreateErrorMessage("Couldn't read Broker/Includes/Basket.asp, so built-in prices can't be shown.")
	ElseIf g_BTP_BasketStatus = "nofix" Then
		s = s & CreateErrorMessage("<b>Prices set here are not being charged yet.</b> Broker/Includes/BrokerPricing.asp on this server doesn't apply them (no BK_BrokerPrice), so brokers pay the built-in prices shown below.")
	End If

	If blnDefault Then
		s = s & "<p><b>Default prices for all brokers</b> &nbsp;|&nbsp; <a href=""" & BTP_H(strBrokerUrl) & """>Back to " & strName & "</a></p>" & _
			"<p>Every broker pays these unless they have their own price for an item. Blank = built-in price.</p>" & _
			"<p><i>Changes here affect <b>every</b> broker that doesn't have their own price for the item.</i></p>"
	Else
		s = s & "<p><b>Broker:</b> " & strName & "</p>" & _
			"<p>What this broker pays per student for each product." & BTP_IIf(blnEdit, " Leave a field blank to use the default price.", "") & "</p>"
	End If

	If blnEdit Then
		s = s & "<form method=""post"" action=""" & BTP_H(strViewUrl) & """>" & _
			"<input type=""hidden"" name=""do"" value=""save"">" & _
			"<input type=""hidden"" name=""Token"" value=""" & BTP_H(BTP_Token()) & """>" & _
			"<p>Fill every price with <input id=""btpPct"" type=""text"" size=""3"" value=""10"">% off the " & BTP_IIf(blnDefault, "built-in", "default") & " price " & _
			"<input type=""button"" id=""btpFill"" value=""Fill""> <input type=""button"" id=""btpClear"" value=""Clear all""></p>"
	End If

	s = s & "<table class=""btp"" cellspacing=""0"">"
	strGroup = ""
	intChanged = 0
	For Each row In BP_Catalog()
		k = row(0)
		If row(1) <> strGroup Then
			strGroup = row(1)
			s = s & "<tr class=""grp""><td colspan=""3"">" & BTP_H(strGroup)
			If blnEdit Then s = s & " &nbsp;<a href=""#"" onclick=""return btpClearGroup(this)"">clear</a>"
			s = s & "</td></tr>"
		End If

		blnHasInherited = BTP_Inherited(blnDefault, objBase, objDefaults, k, dblInherited)
		If objOwn.Exists(k) Then intChanged = intChanged + 1

		' Where the charged price comes from
		If objOwn.Exists(k) Then
			strSource = BTP_IIf(blnDefault, "default", "this broker's price")
		ElseIf Not blnDefault And objDefaults.Exists(k) Then
			strSource = "default"
		ElseIf objBase.Exists(k) Then
			strSource = "built-in"
		Else
			strSource = "not set"
		End If

		strHidden = ""
		If Not blnDefault Then
			If Not BP_IsVisible(objVisible, k) Then strHidden = " <span class=""hid"">(hidden on Products tab)</span>"
		End If

		s = s & "<tr data-grp=""" & BTP_H(strGroup) & """><td>" & BTP_H(row(2)) & " <span class=""id"">(" & BTP_H(k) & ")</span>" & strHidden & "</td>"

		If blnEdit Then
			If Len(strErrors) > 0 And strDo = "save" Then
				strValue = Request.Form("p_" & k) & ""
			ElseIf objOwn.Exists(k) Then
				strValue = BTP_Plain(objOwn(k))
			Else
				strValue = ""
			End If
			s = s & "<td class=""num"">$<input class=""p"" type=""text"" name=""p_" & BTP_H(k) & """ value=""" & BTP_H(strValue) & """" & _
				BTP_IIf(blnHasInherited, " data-inherited=""" & BTP_Plain(dblInherited) & """ placeholder=""" & BTP_Plain(dblInherited) & """", "") & "></td>" & _
				"<td class=""src"">" & BTP_IIf(blnHasInherited, BTP_IIf(blnDefault, "built-in ", "default ") & BTP_Money(dblInherited), "no built-in price") & "</td></tr>"
		Else
			If objOwn.Exists(k) Then
				s = s & "<td class=""num own"">" & BTP_Money(objOwn(k)) & "</td>"
			ElseIf blnHasInherited Then
				s = s & "<td class=""num"">" & BTP_Money(dblInherited) & "</td>"
			Else
				s = s & "<td class=""num src"">&mdash;</td>"
			End If
			If g_BTP_Shipping.Exists(k) Then
				If g_BTP_Shipping(k) > 0 Then strSource = strSource & " &nbsp;+ " & BTP_Money(g_BTP_Shipping(k)) & " shipping"
			End If
			s = s & "<td class=""src"">" & strSource & "</td></tr>"
		End If
	Next
	s = s & "</table>"

	If blnEdit Then
		s = s & "<p class=""btp-bar""><input type=""submit"" value=""Save prices""> &nbsp; <a href=""" & BTP_H(strViewUrl) & """>Cancel</a></p></form>" & _
			"<script>(function(){" & _
			"var ins=document.querySelectorAll('.btp input.p');" & _
			"document.getElementById('btpFill').onclick=function(){var p=parseFloat(document.getElementById('btpPct').value);if(isNaN(p))return;" & _
				"for(var i=0;i<ins.length;i++){var b=ins[i].getAttribute('data-inherited');if(b===null)continue;ins[i].value=(Math.round(parseFloat(b)*(100-p))/100).toFixed(2);}};" & _
			"document.getElementById('btpClear').onclick=function(){for(var i=0;i<ins.length;i++){ins[i].value='';}};" & _
			"window.btpClearGroup=function(a){var tr=a.parentNode.parentNode.nextSibling;" & _
				"while(tr&&tr.className!=='grp'){var x=tr.querySelector('input.p');if(x)x.value='';tr=tr.nextSibling;}return false;};" & _
			"})();</script>"
	Else
		s = s & "<p class=""btp-bar""><input type=""button"" value=""Edit prices"" onclick=""location.href='" & Replace(strEditUrl, "'", "\'") & "'"">"
		If Not blnDefault Then s = s & " &nbsp; <a href=""" & BTP_H(strDefaultUrl) & """>Default prices for all brokers</a>"
		s = s & "</p>"
		If intChanged > 0 Then
			s = s & "<form method=""post"" action=""" & BTP_H(strViewUrl) & """ " & _
				"onsubmit=""return confirm('Remove all " & intChanged & " custom price(s)" & BTP_IIf(blnDefault, " for ALL brokers", " for this broker") & "?');"">" & _
				"<input type=""hidden"" name=""do"" value=""reset"">" & _
				"<input type=""hidden"" name=""Token"" value=""" & BTP_H(BTP_Token()) & """>" & _
				"<input type=""submit"" value=""Remove " & BTP_IIf(blnDefault, "all default prices", "this broker's " & intChanged & " custom price(s)") & """></form>"
		End If
	End If

	CreateAdminPage "\Admin\main.tpl", strBreadCrumbsNav, s, "Edit Broker: Prices", strMainMenu, strSubMenu, True
End Sub
%>
