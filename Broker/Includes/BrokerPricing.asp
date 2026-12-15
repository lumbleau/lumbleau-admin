<%
'==============================================================================
' Broker pricing and package rules, shared by BrokerWizard.asp and Order.asp.
'
' Prices follow Kent's rule in Order.asp exactly, so the wizard shows what the
' card is charged:
'   - Textbook (no ClassName): Textbooks price + USPS shipping (sp_RetrieveTextbookPrices)
'   - Class named "...-Individual", "Salesperson College Equivalent Courses" or
'     "Broker Exam Passing Course - Package": its price from sp_RetrieveClassPrices
'   - "Continuing Education": its price from sp_RetrieveClassPrices, else
'     Classes.ClassPrice, else the Price in PackagesInitial (Kent's rule had $0)
'   - Any other class (a course inside a package): $0
'   - Amounts are rounded to whole dollars, as Order.asp does.
'   - EXCEPT: a price set in master admin (Edit Broker > Prices, table
'     BrokerPrices) replaces all of the above for that item. This broker's own
'     price wins over the default for all brokers ('*'). See BK_LoadBrokerPrices.
'
' Packages (keys from PackagesInitial in Includes/Basket.asp):
'   S1  carrier 1_10, choose 3 of 1_1..1_9, Principles (1_1) and Practice (1_2) required
'   B1  carrier 3_1,  choose 5 of 3_10, 3_2..3_9
'
' Names start with BK_ so they can't clash with Order.asp's own subs.
'==============================================================================

Dim g_objBKClassPrices, g_objBKBookPrices, g_objBKConnection, g_objBKOverrides

' Loads both price lists once per request (Gomer broker gets Gomer prices).
Sub BK_LoadPrices(objConnection)
	Dim cmd, rs, blnGomer
	If IsObject(g_objBKClassPrices) Then Exit Sub
	Set g_objBKConnection = objConnection
	Set g_objBKClassPrices = CreateObject("Scripting.Dictionary")
	Set g_objBKBookPrices = CreateObject("Scripting.Dictionary")

	blnGomer = BK_IsGomer()
	Set cmd = Server.CreateObject("ADODB.Command")
	Set cmd.ActiveConnection = objConnection
	cmd.CommandText = "sp_RetrieveClassPrices"
	cmd.CommandType = 4	' adCmdStoredProc
	cmd.Parameters.Append cmd.CreateParameter("@Gomer", 11, 1, 1, blnGomer)	' adBoolean, adParamInput
	Set rs = cmd.Execute()
	Do While Not rs.EOF
		If Len(rs("ClassName").Value & "") > 0 Then g_objBKClassPrices(rs("ClassName").Value & "") = rs("ClassPrice").Value
		rs.MoveNext
	Loop
	Set rs = Nothing
	Set cmd = Nothing

	Set cmd = Server.CreateObject("ADODB.Command")
	Set cmd.ActiveConnection = objConnection
	cmd.CommandText = "sp_RetrieveTextbookPrices"
	cmd.CommandType = 4	' adCmdStoredProc
	Set rs = cmd.Execute()
	Do While Not rs.EOF
		If Len(rs("Title").Value & "") > 0 Then g_objBKBookPrices(rs("Title").Value & "") = "Price=" & rs("Price").Value & "&USPSShipping=" & rs("USPSShipping").Value
		rs.MoveNext
	Loop
	Set rs = Nothing
	Set cmd = Nothing

	Set g_objBKOverrides = BK_LoadBrokerPrices(objConnection, Session("UserID") & "")
End Sub

' Prices set in master admin (Edit Broker > Prices) for this broker:
' PackageID -> price. Defaults ('*') first, then the broker's own, so the
' broker's own price wins. Empty if the BrokerPrices table doesn't exist.
Function BK_LoadBrokerPrices(objConnection, strBrokerID)
	Dim d, rs, strSQL
	Set d = CreateObject("Scripting.Dictionary")
	On Error Resume Next
	Err.Clear
	strSQL = "SELECT PackageID, Price, CASE WHEN BrokerID = '*' THEN 0 ELSE 1 END AS IsOwn FROM BrokerPrices WHERE BrokerID = '*'"
	If Len(strBrokerID) > 0 Then strSQL = strSQL & " OR BrokerID = " & StrToDB(strBrokerID)
	strSQL = strSQL & " ORDER BY IsOwn"
	Set rs = RecordSetOpen(objConnection, strSQL, "", "", "", "")
	If Err.Number = 0 Then
		Do While Not rs.EOF
			If Not IsNull(rs("Price")) Then d(rs("PackageID").Value & "") = Round(CDbl(rs("Price")), 2)
			rs.MoveNext
			If Err.Number <> 0 Then Exit Do
		Loop
		rs.Close
	End If
	Set rs = Nothing
	Err.Clear
	On Error GoTo 0
	Set BK_LoadBrokerPrices = d
End Function

' True (and the price) if master admin set a price for this item.
Function BK_BrokerPrice(strID, dblPrice)
	BK_BrokerPrice = False
	If Not IsObject(g_objBKOverrides) Then Exit Function
	If g_objBKOverrides.Exists(strID) Then
		dblPrice = g_objBKOverrides(strID)
		BK_BrokerPrice = True
	End If
End Function

Function BK_IsGomer()
	BK_IsGomer = False
	If Len(g_GomerBroker & "") > 0 Then BK_IsGomer = (Session("UserID") & "" = g_GomerBroker & "")
End Function

' Whole dollars, the way FormatCurrency(x, 0) rounds in Order.asp
Function BK_Whole(v)
	BK_Whole = 0
	If IsNull(v) Or IsEmpty(v) Then Exit Function
	v = Replace(Replace(v & "", "$", ""), ",", "")
	If Len(v) = 0 Or Not IsNumeric(v) Then Exit Function
	BK_Whole = CDbl(FormatNumber(CDbl(v), 0, -1, 0, 0))
End Function

Function BK_ClassName(objPackages, strID)
	BK_ClassName = ""
	If Not objPackages.Exists(strID) Then Exit Function
	BK_ClassName = GetValueByParamName(objPackages(strID), "ClassName") & ""
	If BK_ClassName = "Broker Exam Passing Course" Then BK_ClassName = "Broker Exam Passing Course - Package"
End Function

Function BK_IsPricedClass(strName)
	BK_IsPricedClass = (InStr(strName, "-Individual") > 0 Or strName = "Salesperson College Equivalent Courses" Or strName = "Broker Exam Passing Course - Package")
End Function

' Price per student
Function BK_ItemPrice(objPackages, strID)
	Dim strName, strTitle, dblOverride
	BK_ItemPrice = 0
	If Not objPackages.Exists(strID) Then Exit Function
	If BK_BrokerPrice(strID, dblOverride) Then
		BK_ItemPrice = dblOverride
		Exit Function
	End If
	strName = BK_ClassName(objPackages, strID)
	If Len(strName) = 0 Then
		strTitle = GetValueByParamName(objPackages(strID), "BookTitle") & ""
		If g_objBKBookPrices.Exists(strTitle) Then BK_ItemPrice = BK_Whole(GetValueByParamName(g_objBKBookPrices(strTitle), "Price"))
	ElseIf strName = "Continuing Education" Then
		BK_ItemPrice = BK_CEPrice(objPackages, strID)
	ElseIf BK_IsPricedClass(strName) Then
		If g_objBKClassPrices.Exists(strName) Then BK_ItemPrice = BK_Whole(g_objBKClassPrices(strName))
	End If
End Function

' Continuing Education package price
Function BK_CEPrice(objPackages, strID)
	Dim objRS, strClassID
	BK_CEPrice = 0
	If g_objBKClassPrices.Exists("Continuing Education") Then BK_CEPrice = BK_Whole(g_objBKClassPrices("Continuing Education"))
	If BK_CEPrice > 0 Then Exit Function
	strClassID = GetValueByParamName(objPackages(strID), "ClassID") & ""
	If Len(strClassID) > 0 And IsObject(g_objBKConnection) Then
		Set objRS = RecordSetOpen(g_objBKConnection, "SELECT ClassPrice FROM Classes WHERE ClassID = " & StrToDB(strClassID), "", "", "", "")
		If Not objRS.EOF Then BK_CEPrice = BK_Whole(objRS("ClassPrice"))
		objRS.Close
		Set objRS = Nothing
	End If
	If BK_CEPrice > 0 Then Exit Function
	BK_CEPrice = BK_Whole(GetValueByParamName(objPackages(strID), "Price"))
End Function

' Shipping per student (textbooks only; Order.asp charges it for ServiceType 0 and 1)
Function BK_ItemShipping(objPackages, strID, strServiceType)
	Dim strTitle
	BK_ItemShipping = 0
	If Not objPackages.Exists(strID) Then Exit Function
	If strServiceType <> "0" And strServiceType <> "1" And strServiceType <> "" Then Exit Function
	If Len(BK_ClassName(objPackages, strID)) > 0 Then Exit Function
	strTitle = GetValueByParamName(objPackages(strID), "BookTitle") & ""
	If g_objBKBookPrices.Exists(strTitle) Then BK_ItemShipping = BK_Whole(GetValueByParamName(g_objBKBookPrices(strTitle), "USPSShipping"))
End Function

'------------------------------------------------------------------------------
' Packages
'------------------------------------------------------------------------------
Function BK_PackageCarriers()
	BK_PackageCarriers = Array("1_10", "3_1")
End Function

Function BK_PackageName(strCarrier)
	Select Case strCarrier
		Case "1_10": BK_PackageName = "Salesperson Package S1"
		Case "3_1":  BK_PackageName = "Broker Package B1"
		Case Else:   BK_PackageName = ""
	End Select
End Function

Function BK_PackageMembers(strCarrier)
	Select Case strCarrier
		Case "1_10": BK_PackageMembers = Array("1_1", "1_2", "1_3", "1_4", "1_5", "1_6", "1_7", "1_8", "1_9")
		Case "3_1":  BK_PackageMembers = Array("3_10", "3_2", "3_3", "3_4", "3_5", "3_6", "3_7", "3_8", "3_9")
		Case Else:   BK_PackageMembers = Array()
	End Select
End Function

Function BK_PackagePick(strCarrier)
	Select Case strCarrier
		Case "1_10": BK_PackagePick = 3
		Case "3_1":  BK_PackagePick = 5
		Case Else:   BK_PackagePick = 0
	End Select
End Function

' Courses every student in the package must take
Function BK_PackageRequired(strCarrier)
	Select Case strCarrier
		Case "1_10": BK_PackageRequired = Array("1_1", "1_2")
		Case Else:   BK_PackageRequired = Array()
	End Select
End Function

Function BK_InArray(arr, v)
	Dim x
	BK_InArray = False
	For Each x In arr
		If x = v Then
			BK_InArray = True
			Exit Function
		End If
	Next
End Function

' Package a basket key belongs to as a course ("" if none)
Function BK_CarrierOfMember(strID)
	Dim c
	BK_CarrierOfMember = ""
	For Each c In BK_PackageCarriers()
		If BK_InArray(BK_PackageMembers(c), strID) Then
			BK_CarrierOfMember = c
			Exit Function
		End If
	Next
End Function

Function BK_IsCarrier(strID)
	BK_IsCarrier = BK_InArray(BK_PackageCarriers(), strID)
End Function

Function BK_MemberCount(objBasket, strCarrier)
	Dim m, n
	n = 0
	For Each m In BK_PackageMembers(strCarrier)
		If objBasket.Exists(m) Then n = n + 1
	Next
	BK_MemberCount = n
End Function

' "" when the cart can be ordered, otherwise what's wrong with it.
Function BK_CartError(objBasket)
	Dim c, m, n, strName
	BK_CartError = ""
	For Each c In BK_PackageCarriers()
		strName = BK_PackageName(c)
		n = BK_MemberCount(objBasket, c)
		If objBasket.Exists(c) Then
			If n <> BK_PackagePick(c) Then
				BK_CartError = strName & ": please choose exactly " & BK_PackagePick(c) & " courses (" & n & " chosen)."
				Exit Function
			End If
			For Each m In BK_PackageRequired(c)
				If Not objBasket.Exists(m) Then
					BK_CartError = strName & ": Real Estate Principles and Real Estate Practice are required."
					Exit Function
				End If
			Next
		ElseIf n > 0 Then
			BK_CartError = "Courses from the " & strName & " are in the cart without the package. Please open the package again and continue."
			Exit Function
		End If
	Next
End Function

' Removes a package and its courses from the basket
Sub BK_RemovePackage(objBasket, strCarrier)
	Dim m
	If objBasket.Exists(strCarrier) Then objBasket.Remove strCarrier
	For Each m In BK_PackageMembers(strCarrier)
		If objBasket.Exists(m) Then objBasket.Remove m
	Next
End Sub
%>
