<!-- #include file="Includes/begin.asp" -->
<!-- #include file="../includes/simlib.asp" -->
<!-- #include file="Includes/Brokers.asp" -->
<!-- #include file="Includes/Basket.asp" -->
<!-- #include file="Includes/BrokerPricing.asp" -->
<!-- #include file="Includes/PortalLayout.asp" -->
<!-- #include file="../VNLibs/vnxupload.asp" -->
<!-- #include file="../VNLibs/Data.jsp" -->

<%

'Global declaration
Dim objClassPrices
Dim objTextbookPrices

'------------------------------------------------------------------------------
' Portal look (PortalLayout.asp). Payment logic below is Kent's, unchanged.
'------------------------------------------------------------------------------
Function OR_Alert(strMessage)
	OR_Alert = ""
	If Len(strMessage & "") > 0 Then OR_Alert = "<div class=""pl-alert"" role=""alert"">" & strMessage & "</div>"
End Function

Function OR_Field(strLabel, strControl)
	OR_Field = "<div class=""pl-field""><label>" & strLabel & "</label>" & strControl & "</div>"
End Function

Function OR_Input(strName, strValue, strAutocomplete)
	OR_Input = "<input type=""text"" name=""" & strName & """ value=""" & Server.HTMLEncode (strValue & "") & """ autocomplete=""" & strAutocomplete & """>"
End Function

Sub OR_RenderPage(strTitle, strIntro, strBody, strFirstName, strLastName)
	Dim strFirst, strLast
	strFirst = Session("UserFirstName") & ""
	strLast = Session("UserLastName") & ""
	If Len(strFirst & strLast) = 0 Then
		strFirst = strFirstName & ""
		strLast = strLastName & ""
	End If
	Response.Write PL_Head(strTitle)
	Response.Write PL_Header("order", strFirst, strLast)
	Response.Write "<main class=""pl-main"">" & _
		"<section class=""pl-hero""><div><h1>" & PL_H(strTitle) & "</h1>"
	If Len(strIntro) > 0 Then Response.Write "<p class=""pl-muted"">" & strIntro & "</p>"
	Response.Write "</div></section>" & strBody & "</main>" & PL_Footer(True)
End Sub

Function GetOrderData(objConnection, strUserID, objBasket, objPackages, strXMLFile, dblClassesTotal, dblSHTotal, dblBalance)

	intStudentCount = 0
	set objXMLDocument = Server.CreateObject ("Microsoft.XMLDOM")
	objXMLDocument.async = true

	if objXMLDocument.load (strXMLFile) then
		set objXMLStudents = objXMLDocument.getElementsByTagName ("student")
		if objXMLStudents.length > 0 then
			intStudentCount = objXMLStudents.length
		end if
	end if

	if intStudentCount > 0 then

		dblPayTotal = 0
		objKeys = objBasket.Keys
		intFl = 1

		for i = 0 to objBasket.Count - 1
            
			strPackageID = objKeys (i)

			if objPackages.Exists (strPackageID) then
                
				strClassID = GetValueByParamName (objPackages (strPackageID), "ClassID")
				strBookID = GetValueByParamName (objPackages (strPackageID), "BookID")

				'strPrice = GetValueByParamName (objPackages (strPackageID), "Price")
                strClassNameOrBookTitle = GetValueByParamName (objPackages (strPackageID), "ClassName")
                
                If strClassNameOrBookTitle = "Broker Exam Passing Course" Then
                    strClassNameOrBookTitle = "Broker Exam Passing Course - Package"
                End If
                
                If strClassNameOrBookTitle = "" Then
                    'Textbook
                    strClassNameOrBookTitle = GetValueByParamName (objPackages (strPackageID), "BookTitle")
        		    strPrice = FormatCurrency(GetValueByParamName(objTextbookPrices.Item(strClassNameOrBookTitle), "Price"), 0)
                    strGroundService = FormatCurrency(GetValueByParamName(objTextbookPrices.Item(strClassNameOrBookTitle), "USPSShipping"), 0)
                Else
                    'Class
                    If InStr(strClassNameOrBookTitle, "-Individual") Or strClassNameOrBookTitle = "Salesperson College Equivalent Courses" Or strClassNameOrBookTitle = "Broker Exam Passing Course - Package" Then
                        strPrice = FormatCurrency(objClassPrices.Item(strClassNameOrBookTitle), 0)
                    ElseIf strClassNameOrBookTitle = "Continuing Education" Then
                        ' CE was $0 under the old rule; priced in Includes/BrokerPricing.asp
                        strPrice = FormatCurrency(BK_ItemPrice(objPackages, strPackageID), 0)
                    Else
                        strPrice = FormatCurrency(0, 0)
                    End If
                    strGroundService = 0
                End If

                ' A price set in master admin (Edit Broker > Prices) wins, the same
                ' way BK_ItemPrice does for the order wizard. Shipping is unchanged.
                If BK_BrokerPrice(strPackageID, dblBrokerPrice) Then strPrice = FormatNumber(dblBrokerPrice, 2, -1, 0, 0)

				if not IsNumeric (strPrice) then strPrice = Replace (strPrice, ".", ",")
				if not IsNumeric (strPrice) then strPrice = "0"
				strPrinciplesOption = GetValueByParamName (objPackages (strPackageID), "Principles")
				strSuccessStreamingOption = GetValueByParamName (objPackages (strPackageID), "SuccessStreaming")
				strPassingStreamingOption = GetValueByParamName (objPackages (strPackageID), "PassingStreaming")
				strTextbookOption = GetValueByParamName (objPackages (strPackageID), "Textbook")
				strWorkbookOption = GetValueByParamName (objPackages (strPackageID), "Workbook")
				strDVDOption = GetValueByParamName (objPackages (strPackageID), "DVD")
					
				strAmount = GetValueByParamName (objBasket (strPackageID), "Amount")
				strServiceType = GetValueByParamName (objBasket (strPackageID), "ServiceType")
					
				if not IsNumeric (strAmount) then strAmount = "0"
                
				if CInt (strAmount) > 0 then
                    
			        If strBookID <> "" Then
				        strSQL = "SELECT Title 'ClassName', USPSShipping 'GroundService', 0 '2DayService' FROM Textbooks WHERE BookID = " & StrToDB (strBookID)
			        Else
					    strSQL = "SELECT ClassName, GroundService, [2DayService] FROM Classes WHERE ClassID = " & StrToDB (strClassID)
                    End If
					set objRecordSet = RecordSetOpen (objConnection, strSQL, "", "", "", "")
                    
					if not objRecordSet.Eof then
                        
						strClassName = Var2Str (objRecordSet ("ClassName"))
						'strGroundService = Var2Str (objRecordSet ("GroundService"))
						str2DayService = Var2Str (objRecordSet ("2DayService"))
						strVideoOption = "0"
						if Len (strServiceType) = 0 then strServiceType = "0"
						If strTextbookOption = "1" Then
							strTextbookOption = "Yes"
						else
							strTextbookOption = "&nbsp;"
						end if
						if strWorkbookOption = "1" then
							strWorkbookOption = "Yes"
						else
							strWorkbookOption = "&nbsp;"
						end if
						if strDVDOption = "1" then
							strDVDVideoOption = "Yes"
						else
							strDVDVideoOption = "&nbsp;"
						end if
						dblClassTotal = CDbl (strPrice)
						if strServiceType = "1" Or strServiceType = "0" then
							dblClassSH = CDbl (strGroundService)
						elseif strServiceType = "2" then
							dblClassSH = CDbl (str2DayService)
						else
							dblClassSH = 0
						end if
						If intFl = 1 Then
							strBG = "bg1"
							intFl = 2
						Else
							strBG = "bg3"
							intFl = 1
						End If
						strOptions = ""

                        If strUserID <> g_GomerBroker Then
						    if strPrinciplesOption = "1" Then
							    if Len (strOptions) > 0 then strOptions = strOptions & "; "
							    strOptions = strOptions &	"Principles"
						    end if
						    if strSuccessStreamingOption = "1" Then
							    if Len (strOptions) > 0 then strOptions = strOptions & "; "
							    strOptions = strOptions & "Success Streaming"
						    end if
						    if strPassingStreamingOption = "1" Then
							    if Len (strOptions) > 0 then strOptions = strOptions & "; "
							    strOptions = strOptions & "Passing Streaming"
						    end if
                        End If


						strResult = strResult & "<tr class=""" & strBG & """><td width=""40%"">" & strClassName & "<br><span class=""t3 c5"">" & strOptions & "</span></td><td align=""center"">" & strTextbookOption & "</td><td align=""center"">" & strWorkbookOption & "</td><td align=""center"">" & strDVDVideoOption & "</td><td align=""right"">$" & FormatNumber (dblClassTotal, 2) & "</td><td align=""right"">$" & FormatNumber (dblClassSH, 2) & "</td><td align=""center"">" & strAmount & "</td></tr>"
					end if
					dblSHTotal = dblSHTotal + (dblClassSH * CInt (strAmount))
					dblClassesTotal = dblClassesTotal + (dblClassTotal * CInt (strAmount))
					objRecordSet.Close
					set objRecordSet = Nothing
				else
					objBasket.Remove (strPackageID)
				end if
			end if
		next
        
		if Len (strResult) > 0 then
            If Session("UserID") <> g_GomerBroker Then
			    dblPayTotal = (dblClassesTotal + dblSHTotal) - dblBalance
			    if dblPayTotal < 0 then dblPayTotal = 0
            End If
			strResult = "" &_
			"<table width=""100%"" border=""0"" cellspacing=""1"" cellpadding=""3"" class=""bg1"">" &_
				"<tr class=""bg2""> " &_
					"<td><strong>Class Name</strong></td>" &_
					"<td align=""center""><strong>Textbook</strong></td>" &_
					"<td align=""center""><strong>Workbook</strong></td>" &_
					"<td align=""center""><strong>DVD</strong></td>" &_
					"<td align=""center""><strong>Price</strong></td>" &_
					"<td align=""center""><strong>S&amp;H</strong></td>" &_
					"<td align=""center""><strong>Quantity</strong></td>" &_
				"</tr>" &_
				strResult &_
				"<tr>" &_
					"<td colspan=""7"">" &_
						"<table width=""100%"" border=""0"" cellspacing=""0"" cellpadding=""1"" class=""bg2""><tr><td></td></tr></table>" &_
					"</td>" &_
				"</tr>" &_
				"<tr><td colspan=""4""><b>Total</b></td><td align=""right""><b>$" & FormatNumber (dblClassesTotal, 2) & "</b></td><td align=""right""><b>$" & FormatNumber (dblSHTotal, 2) & "</b></td><td colspan=""2""></td></tr>" &_
				"<tr><td colspan=""7"" align=""right""><br><b>Grand Total: $" & FormatNumber (dblClassesTotal + dblSHTotal, 2) & "</b></td></tr>"

                If Session("UserID") <> g_GomerBroker Then
				    strResult = strResult & "<tr><td colspan=""7"" align=""right""><b>Additional amount billed to your credit card: $" & FormatNumber (dblPayTotal, 2) & "</b></td></tr>"
                End If
                
                strResult = strResult & _
				"<form action=""Order.asp?action=add"" method=""post"">" &_
				"<tr><td colspan=""7"" align=""center""><br><input type=""submit"" value=""Transact and View printable Report""></td></tr>" &_
				"</form>" &_
			"</table>"
			if intStudentCount > 0 then
                If Session("UserID") <> g_GomerBroker Then
				    strResult = "<b>Balance: $" & FormatNumber (dblBalance, 2) & "</b><br><br><b>Amount of Students: " & intStudentCount & "</b><br><br>" & strResult
                End If
			end if
		else
			strResult = "<center><b>No Courses in Shopping Cart</b></center>"
		end if
	else
		strResult = "<center><b>No Students in Shopping Cart</b></center>"
	end if

	GetOrderData = strResult

End Function
	
Function GetBalanceOrderData (objConnection, strUserID, strPayTotal)
	strResult = "" &_
		"<section class=""pl-panel co-narrow"">" &_
		"<form action=""Order.asp?action=add&type=balance"" method=""post"" class=""pl-form"">" &_
			"<p class=""pl-muted"">Your current balance is <b>$" & FormatNumber (GetBalance (objConnection, strUserID), 2) & "</b>. " &_
			"Money you add is used automatically on your next orders.</p>" &_
			"<div class=""pl-field""><label for=""PayTotal"">Amount to add ($)</label>" &_
			"<input type=""text"" id=""PayTotal"" name=""PayTotal"" inputmode=""decimal"" value=""" & Server.HTMLEncode (strPayTotal & "") & """></div>" &_
			"<button type=""submit"" class=""pl-btn"">Continue to payment</button>" &_
		"</form></section>"
	GetBalanceOrderData = strResult
end function
	
function OrderDataAdd (objConnection, strBrokerID, strBrokerOrderID, objBasket, objPackages, strXMLFile, dblClassesTotal, dblSHTotal, dblBalance, dblPayTotal)

	intResult = VN_INT_UNKNOWN_ERROR
	bolCanContinue = false
	set objXMLDocument = Server.CreateObject ("Microsoft.XMLDOM")
	objXMLDocument.async = true
	redim arrStudentID (-1)
	intStudentCount = 0

	if objXMLDocument.load (strXMLFile) then
			
		set objXMLStudents = objXMLDocument.getElementsByTagName ("student")

		if objXMLStudents.length > 0 then

			intStudentCount = objXMLStudents.length
			redim arrStudentID (intStudentCount - 1)
			bolCanContinue = true

			for i = 0 to objXMLStudents.length - 1
				strStudentUserID = Var2Str (objXMLStudents.item (i).getAttribute ("UserID"))
				if Len (strStudentUserID) = 0 then
					strStudentUserID = GenerateUID ("S")

					'strLogin = objXMLStudents.item (i).getAttribute ("Login")
					strLogin = objXMLStudents.item (i).getAttribute ("Email")

					strPassword = objXMLStudents.item (i).getAttribute ("Password")
					strFirstName = objXMLStudents.item (i).getAttribute ("FirstName")
					strLastName = objXMLStudents.item (i).getAttribute ("LastName")
					strEmail = objXMLStudents.item (i).getAttribute ("Email")
					strAddress1 = objXMLStudents.item (i).getAttribute ("Address1")
					strAddress2 = objXMLStudents.item (i).getAttribute ("Address2")
					strCity = objXMLStudents.item (i).getAttribute ("City")
					strStateID = objXMLStudents.item (i).getAttribute ("StateID")
					strZipCode = objXMLStudents.item (i).getAttribute ("ZipCode")
					strPhone = objXMLStudents.item (i).getAttribute ("Phone")
					strFax = objXMLStudents.item (i).getAttribute ("Fax")
					strLicenseState = objXMLStudents.item (i).getAttribute ("LicenseState")
					strLicenseExamDate = objXMLStudents.item (i).getAttribute ("LicenseExamDate")
                    
					strSQLArray = strSQLArray & "INSERT INTO Users (UserID, UserGroupID, Login, Password, FirstName, LastName, Email, IsActive, ConvertedToSingleAccount) VALUES (" & StrToDB (strStudentUserID) & ", " & StrToDB (VN_STR_USERGROUPS_CUSTOMERS) & ", " & StrToDB (strLogin) & ", " & StrToDB (strPassword) & ", " & StrToDB (strFirstName) & ", " & StrToDB (strLastName) & ", " & StrToDB (strEmail) & ", 1, 1)" & vbCrLf &_
						"INSERT INTO Customers (UserID, Address1, Address2, City, StateID, ZipCode, Phone, Fax, RegistrationDate, LicenseState, LicenseExamDate, BrokerID, LockDate) VALUES (" & StrToDB (strStudentUserID) & ", " & StrToDB (strAddress1) & ", " & StrToDB (strAddress2) & ", " & StrToDB (strCity) & ", " & StrToDB (strStateID) & ", " & StrToDB (strZipCode) & ", " & StrToDB (strPhone) & ", " & StrToDB (strFax) & ", GETDATE (), " & StrToDB (strLicenseState) & ", " & StrToDB (strLicenseExamDate) & ", " & StrToDB (strBrokerID) & ", DATEADD (Year , 1 , GETDATE()))" & vbCrLf
				end if
				arrStudentID (i) = strStudentUserID
			next
			if Len (strSQLArray) > 0 then
				if InsertData (objConnection, strSQLArray) < 0 then bolCanContinue = false
			end if
		end if
		DeleteFile strXMLFile
	end if

	if bolCanContinue and objBasket.Count > 0 then
		strBrokerOrderID = GenerateUID ("B")
        'The total price for the sum of all classes and textbooks is written to the BrokerOrders table
		strSQL = "INSERT INTO BrokerOrders (OrderID, UserID, [Date], Amount, [S&H], BalanceUsed, OrderEntryType, OrderType, IsSuccessful) VALUES (" & StrToDB (strBrokerOrderID) & ", " & StrToDB (strBrokerID) & ", GETDATE (), 0, 0, 0, 3, 1, 0)"
		ConnectionExecuteSQL objConnection, strSQL
		if Err.Number <> 0 then exit function
		
		objKeys = objBasket.Keys
		
		intFl = 1
		for i = 0 to objBasket.Count - 1
			strPackageID = objKeys (i)
			if objPackages.Exists (strPackageID) then
				ClassItemGet objPackages, strPackageID, strClassOptions

				strClassID = GetValueByParamName (objPackages (strPackageID), "ClassID")
                strBookID = GetValueByParamName (objPackages (strPackageID), "BookID")

				'strPrice = GetValueByParamName (objPackages (strPackageID), "Price")
                strClassNameOrBookTitle = GetValueByParamName (objPackages (strPackageID), "ClassName")
                
                If strClassNameOrBookTitle = "Broker Exam Passing Course" Then
                    strClassNameOrBookTitle = "Broker Exam Passing Course - Package"
                End If

                If strClassNameOrBookTitle = "" Then
                    'Textbook
                    strClassNameOrBookTitle = GetValueByParamName (objPackages (strPackageID), "BookTitle")
        		    strPrice = FormatCurrency(GetValueByParamName(objTextbookPrices.Item(strClassNameOrBookTitle), "Price"), 0)
                    strGroundService = FormatCurrency(GetValueByParamName(objTextbookPrices.Item(strClassNameOrBookTitle), "USPSShipping"), 0)
                Else
                    'Class
                    If InStr(strClassNameOrBookTitle, "-Individual") Or strClassNameOrBookTitle = "Salesperson College Equivalent Courses" Or strClassNameOrBookTitle = "Broker Exam Passing Course - Package" Then
                        strPrice = FormatCurrency(objClassPrices.Item(strClassNameOrBookTitle), 0)
                    ElseIf strClassNameOrBookTitle = "Continuing Education" Then
                        ' CE was $0 under the old rule; priced in Includes/BrokerPricing.asp
                        strPrice = FormatCurrency(BK_ItemPrice(objPackages, strPackageID), 0)
                    Else
                        strPrice = FormatCurrency(0, 0)
                    End If
                    strGroundService = 0
                End If

                ' A price set in master admin (Edit Broker > Prices) wins, the same
                ' way BK_ItemPrice does for the order wizard. Shipping is unchanged.
                If BK_BrokerPrice(strPackageID, dblBrokerPrice) Then strPrice = FormatNumber(dblBrokerPrice, 2, -1, 0, 0)



				if not IsNumeric (strPrice) then strPrice = Replace (strPrice, ".", ",")
				if not IsNumeric (strPrice) then strPrice = "0"
				strPrinciplesOption = GetValueByParamName (objPackages (strPackageID), "Principles")
				strSuccessStreamingOption = GetValueByParamName (objPackages (strPackageID), "SuccessStreaming")
				strPassingStreamingOption = GetValueByParamName (objPackages (strPackageID), "PassingStreaming")
				strTextbookOption = GetValueByParamName (objPackages (strPackageID), "Textbook")
				strWorkbookOption = GetValueByParamName (objPackages (strPackageID), "Workbook")
				strDVDOption = GetValueByParamName (objPackages (strPackageID), "DVD")
				strAmount = GetValueByParamName (objBasket (strPackageID), "Amount")
				strServiceType = GetValueByParamName (objBasket (strPackageID), "ServiceType")
	            If strServiceType = "" Then strServiceType = "0"
                strVideoOption = "0"

				if not IsNumeric (strAmount) then strAmount = "0"
				if CInt (strAmount) > 0 then
                    
                    If strClassID = "" Then
                        strSQL = "SELECT Title 'ClassName', USPSShipping 'GroundService', 0 '2DayService' FROM Textbooks WHERE BookID = " & StrToDB (strBookID)
                    Else
                        strSQL = "SELECT ClassName, GroundService, [2DayService] FROM Classes WHERE ClassID = " & StrToDB (strClassID)
                    End If
					
					set objRecordSet = RecordSetOpen (objConnection, strSQL, "", "", "", "")

					if not objRecordSet.Eof then
						strClassName = Var2Str (objRecordSet ("ClassName"))
						'strGroundService = Var2Str (objRecordSet ("GroundService"))
						str2DayService = Var2Str (objRecordSet ("2DayService"))
							
						dblClassTotal = CDbl (strPrice)
                        
						if strServiceType = "1" Or strServiceType = "0" then
							dblClassSH = CDbl (strGroundService)
						elseif strServiceType = "2" then
							dblClassSH = CDbl (str2DayService)
						else
							dblClassSH = 0
						end if
                        
						dblSHTotal = dblSHTotal + (dblClassSH * CInt (strAmount))
						dblClassesTotal = dblClassesTotal + (dblClassTotal * CInt (strAmount))
						
                        If strClassID = "" Then
                            EntityID = strBookID
                        Else
                            EntityID = strClassID
                        End If
                        
						strSQL = "INSERT INTO BrokerOrders2Classes (OrderID, PackageID, ClassID, Amount, CreditsUsed, Students, TextBook, Workbook, DVD, Video, WithPrinciples, ServiceType) VALUES (" & StrToDB (strBrokerOrderID) & ", " & StrToDB (strPackageID) & ", " & StrToDB (EntityID) & ", " & NumberToDB (strAmount) & ", 0, " & NumberToDB (UBound (arrStudentID) + 1) & ", " & StrToDB (strTextbookOption) & ", " & StrToDB (strWorkbookOption) & ", " & StrToDB (strDVDOption) & ", " & StrToDB (strVideoOption) & ", " & StrToDB (strPrinciplesOption) & ", " & StrToDB (strServiceType) & ")"

    
						ConnectionExecuteSQL objConnection, strSQL
						if Err.Number <> 0 then exit function

						for j = 0 to UBound (arrStudentID)
							strStudentUserID = arrStudentID (j)
							strStudentOrderID = GenerateUID ("O")
                            
                            'Each class and textbook creates an individual order
							strSQL = "INSERT INTO Orders (OrderID, UserID, [Date], Amount, Discount, [S&H], OrderType, OrderEntryType, IsSuccessful, BrokerOrderID) VALUES (" & StrToDB (strStudentOrderID) & ", " & StrToDB (strStudentUserID) & ", GETDATE (), " & NumberToDB (dblClassTotal) & ", 0, " & NumberToDB (dblClassSH) & ", 1, 3, 0, " & StrToDB (strBrokerOrderID) & ")"
							ConnectionExecuteSQL objConnection, strSQL
							if Err.Number <> 0 then exit function
                            
                            
                            If strClassID = "" Then
							    strSQL = "INSERT INTO Orders2Textbooks (OrderID, BookID, ServiceType, Amount) VALUES (" & StrToDB (strStudentOrderID) & ", " & StrToDB (EntityID) & ", " & StrToDB (strServiceType) & ", " & "0)"
                            Else
							    strSQL = "INSERT INTO Orders2Classes (OrderID, ClassID, TextBook, Workbook, DVD, Video, WithPrinciples, ServiceType, ClassOptions, IsConfirmed) VALUES (" & StrToDB (strStudentOrderID) & ", " & StrToDB (EntityID) & ", " & StrToDB (strTextbookOption) & ", " & StrToDB (strWorkbookOption) & ", " & StrToDB (strDVDOption) & ", " & StrToDB (strVideoOption) & ", " & StrToDB (strPrinciplesOption) & ", " & StrToDB (strServiceType) & ", " & StrToDB (strClassOptions) & ", 0)"
                            End If
                            
							ConnectionExecuteSQL objConnection, strSQL
							if Err.Number <> 0 then exit function
						next
					end if
					objRecordSet.Close
					set objRecordSet = Nothing
				end if
			end if
		next

        If Session("UserID") <> g_GomerBroker Then
		    if dblBalance > (dblClassesTotal + dblSHTotal) then
			    dblBalanceUsed = dblClassesTotal + dblSHTotal
		    else
			    if dblBalance > 0 then
				    dblBalanceUsed = dblBalance
			    else
				    dblBalanceUsed = 0
			    end if
		    end if
		    dblPayTotal = (dblClassesTotal + dblSHTotal) - dblBalanceUsed
        End If

		strSQL = "UPDATE BrokerOrders SET Amount = " & NumberToDB (dblClassesTotal) & ", [S&H] = " & NumberToDB (dblSHTotal) & ", BalanceUsed = " & NumberToDB (dblBalanceUsed) & " WHERE OrderID = " & StrToDB (strBrokerOrderID)
		ConnectionExecuteSQL objConnection, strSQL
		if Err.Number <> 0 then exit function
		objBasket.RemoveAll
		intResult = VN_INT_ADD
	end if
	OrderDataAdd = intResult
end function

Function OrderBalanceDataAdd (objConnection, strBrokerID, strBrokerOrderID, dblPayTotal)
	intResult = VN_INT_UNKNOWN_ERROR
	strBrokerOrderID = GenerateUID("B")

    'The total price for the sum of all classes and textbooks is written to the BrokerOrders table
	strSQL = "INSERT INTO BrokerOrders (OrderID, UserID, [Date], Amount, [S&H], BalanceUsed, OrderEntryType, OrderType, IsSuccessful) VALUES (" & StrToDB (strBrokerOrderID) & ", " & StrToDB (strBrokerID) & ", GETDATE (), " & NumberToDB (dblPayTotal) & ", 0, 0, 3, 1, 0)"
	ConnectionExecuteSQL objConnection, strSQL
	if Err.Number <> 0 then exit function
	intResult = VN_INT_ADD
	OrderBalanceDataAdd = intResult
End Function

function InsertData (objConnection, strSQLArray)

	on error resume next
	InsertData = -1
	Set cmdProc = Server.CreateObject("ADODB.Command")
	Set cmdProc.ActiveConnection = objConnection
	cmdProc.CommandText = "sp_ImportData"
	cmdProc.CommandType = adCmdStoredProc
	cmdProc.Parameters.Append (cmdProc.CreateParameter ("@result", adInteger, adParamReturnValue, 1, intResult))
	cmdProc.Parameters.Append (cmdProc.CreateParameter ("@Data", 201, adParamInput, Len (strSQLArray), strSQLArray))
	cmdProc.Execute null, null, adCmdStoredProc
	if Err.Number = 0 then
		InsertData = cmdProc.Parameters.Item("@result")
	else
		Err.Clear
	end if
	Set cmdProc = Nothing

end function
	
	
Function CreateMerchantForm(objConnection, strOrderID, strUserID, strFirstName, strLastName, strAddress1, strCity, strStateID, strZipCode, strPhone, strEmail, strBillFirstName, strBillLastName, strBillAddress, strBillCity, strBillStateID, strBillZipCode, strShipFirstName, strShipLastName, strShipAddress, strShipCity, strShipStateID, strShipZipCode, dblTotal, strType)

	strResult = strResult & "<FORM id=""OrderForm"" name=""OrderForm"" METHOD=POST ACTION=""Order.asp?action=merchant&type=" & strType & "&x_trans_id=1&x_response_code=1&x_cust_id=" & HexToX32 (Left (strUserID, 23) & "B") & "&x_invoice_num=" & HexToX32 (Left (strOrderID, 23) & "B") & """>"
	'strResult = strResult & "<FORM id=""OrderForm"" name=""OrderForm"" METHOD=POST ACTION=""https://secure.authorize.net/gateway/transact.dll"">"
	
	intTstamp = GetSecondsSince1970()

	'This is probably wrong:
	'strFingerprint = CalculateFP ("lumbleau1", "4B34yY2rNpXU8659", CStr (dblTotal), strOrderID, intTstamp, null)
	'This is probably right:
	strFingerprint = CalculateFP ("lumbleau1", "72Av9CeX63r699Dj", CStr (dblTotal), strOrderID, intTstamp, null)

	strResult = strResult &_
		"<scr" & "ipt LANGUAGE=""JavaScript"">" &_
			"function CopyToBill ()" &_
			"{" &_	
				"document.OrderForm.x_first_name.value=document.OrderForm.FirstName.value;" &_
				"document.OrderForm.x_last_name.value=document.OrderForm.LastName.value;" &_
				"document.OrderForm.x_address.value=document.OrderForm.Address1.value;" &_
				"document.OrderForm.x_city.value=document.OrderForm.City.value;" &_
				"document.OrderForm.x_state.value=document.OrderForm.StateID.value;" &_
				"document.OrderForm.x_zip.value=document.OrderForm.ZipCode.value;" &_
			"}" &_
			"function CopyToShip ()" &_
			"{" &_	
				"document.OrderForm.x_ship_to_first_name.value=document.OrderForm.FirstName.value;" &_
				"document.OrderForm.x_ship_to_last_name.value=document.OrderForm.LastName.value;" &_
				"document.OrderForm.x_ship_to_address.value=document.OrderForm.Address1.value;" &_
				"document.OrderForm.x_ship_to_city.value=document.OrderForm.City.value;" &_
				"document.OrderForm.x_ship_to_state.value=document.OrderForm.StateID.value;" &_
				"document.OrderForm.x_ship_to_zip.value=document.OrderForm.ZipCode.value;" &_
			"}" &_
		"</scr" & "ipt>"
	strResult = strResult &_
		"<input type=""hidden"" name=""x_fp_sequence"" value=""" & Server.HTMLEncode (strOrderID) & """>" &_
		"<input type=""hidden"" name=""x_fp_timestamp"" value=""" & Server.HTMLEncode (intTstamp) & """>" &_
		"<input type=""hidden"" name=""x_fp_hash"" value=""" & Server.HTMLEncode (strFingerprint) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_login"" VALUE=""lumbleau1"">" &_
		"<INPUT TYPE=HIDDEN NAME=""x_amount"" VALUE=""" & Server.HTMLEncode (dblTotal) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_description"" VALUE=""" & Server.HTMLEncode ("Generated UserID: " & strUserID & "<br>Generated OrderID: " & strOrderID & "<br>") & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_cust_id"" VALUE=""" & Server.HTMLEncode (HexToX32 (Left (strUserID, 23) & "B")) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_phone"" VALUE=""" & Server.HTMLEncode (strPhone) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_email"" VALUE=""" & Server.HTMLEncode (strEmail) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_email_customer"" VALUE=""True"">" &_
		"<INPUT TYPE=HIDDEN NAME=""x_invoice_num"" VALUE=""" & Server.HTMLEncode (HexToX32 (Left (strOrderID, 23) & "B")) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_method"" VALUE=""CC"">" &_
		"<INPUT TYPE=HIDDEN NAME=""x_relay_url"" VALUE=""" & g_strPrivateURL & "/Broker/Order.asp?action=merchant&type=" & strType & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""x_relay_response"" VALUE=""True"">" &_
		"<INPUT TYPE=HIDDEN NAME=""FirstName"" VALUE=""" & Server.HTMLEncode (strFirstName) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""LastName"" VALUE=""" & Server.HTMLEncode (strLastName) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""Address1"" VALUE=""" & Server.HTMLEncode (strAddress1) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""City"" VALUE=""" & Server.HTMLEncode (strCity) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""StateID"" VALUE=""" & Server.HTMLEncode (strStateID) & """>" &_
		"<INPUT TYPE=HIDDEN NAME=""ZipCode"" VALUE=""" & Server.HTMLEncode (strZipCode) & """>"
	strResult = strResult &_
		"<div class=""co-layout"">" &_
		"<div class=""co-main"">" &_
			"<section class=""pl-panel"">" &_
				"<h2 class=""pl-h2"">Billing information</h2>" &_
				"<label class=""co-check""><input type=""Checkbox"" onclick=""CopyToBill ();""> Same as my account address</label>" &_
				"<div class=""ac-row"">" &_
					OR_Field ("First name on card", OR_Input ("x_first_name", strBillFirstName, "cc-given-name")) &_
					OR_Field ("Last name on card", OR_Input ("x_last_name", strBillLastName, "cc-family-name")) &_
				"</div>" &_
				OR_Field ("Address", OR_Input ("x_address", strBillAddress, "billing street-address")) &_
				"<div class=""ac-row"">" &_
					OR_Field ("City", OR_Input ("x_city", strBillCity, "billing address-level2")) &_
					OR_Field ("State", CreateSelect ("x_state", null, "=&" & GetSystemValue (objConnection, VN_STR_STATES_ID), strBillStateID, false)) &_
					OR_Field ("Zip", OR_Input ("x_zip", strBillZipCode, "billing postal-code")) &_
				"</div>" &_
			"</section>"
	strResult = strResult &_
			"<section class=""pl-panel"">" &_
				"<h2 class=""pl-h2"">Shipping information</h2>" &_
				"<label class=""co-check""><input type=""Checkbox"" onclick=""CopyToShip ();""> Same as my account address</label>" &_
				"<div class=""ac-row"">" &_
					OR_Field ("First name", OR_Input ("x_ship_to_first_name", strShipFirstName, "shipping given-name")) &_
					OR_Field ("Last name", OR_Input ("x_ship_to_last_name", strShipLastName, "shipping family-name")) &_
				"</div>" &_
				OR_Field ("Address", OR_Input ("x_ship_to_address", strShipAddress, "shipping street-address")) &_
				"<div class=""ac-row"">" &_
					OR_Field ("City", OR_Input ("x_ship_to_city", strShipCity, "shipping address-level2")) &_
					OR_Field ("State", CreateSelect ("x_ship_to_state", null, "=&" & GetSystemValue (objConnection, VN_STR_STATES_ID), strShipStateID, false)) &_
					OR_Field ("Zip", OR_Input ("x_ship_to_zip", strShipZipCode, "shipping postal-code")) &_
				"</div>" &_
			"</section>" &_
			"<section class=""pl-panel"">" &_
				"<h2 class=""pl-h2"">Card details</h2>" &_
				"<div class=""ac-row"">" &_
					OR_Field ("Card number", "<input type=""text"" name=""x_card_num"" value="""" inputmode=""numeric"" autocomplete=""cc-number"">") &_
					OR_Field ("Expiration (MM/YY)", "<input type=""text"" name=""x_exp_date"" value="""" autocomplete=""cc-exp"" placeholder=""MM/YY"">") &_
				"</div>" &_
			"</section>" &_
		"</div>"
	strResult = strResult &_
		"<aside class=""co-side"">" &_
			"<section class=""pl-panel co-summary"">" &_
				"<h2 class=""pl-h2"">Amount due</h2>" &_
				"<p class=""co-total"">$" & Server.HTMLEncode (FormatNumber (dblTotal, 2)) & "</p>" &_
				"<dl class=""co-account"">" &_
					"<dt>Account</dt><dd>" & Server.HTMLEncode (strFirstName & " " & strLastName) & "</dd>" &_
					"<dt>Address</dt><dd>" & Server.HTMLEncode (strAddress1) & "<br>" & Server.HTMLEncode (strCity & ", " & strStateID & " " & strZipCode) & "</dd>" &_
					"<dt>Phone</dt><dd>" & Server.HTMLEncode (strPhone) & "</dd>" &_
					"<dt>Email</dt><dd>" & Server.HTMLEncode (strEmail) & "</dd>" &_
				"</dl>" &_
				"<input type=""Submit"" name=""Submit"" value=""Process Order"" class=""pl-btn pl-btn-block"">" &_
				"<p class=""pl-muted co-secure"">Your card is charged securely through Authorize.Net.</p>" &_
			"</section>" &_
		"</aside>" &_
		"</div>" &_
		"</FORM>"
	CreateMerchantForm = strResult
end function
	
function RequestVariables (objConnection, strPayTotal)
	strResult = strResult & RequestVariableEx ("PayTotal", "Amount", strPayTotal, VN_INT_VARIABLES_NUMBER, 0, 9999, true)
	RequestVariables = strResult
end function

Sub RetrieveClassPrices(objConnection)

	Set cmdProc = Server.CreateObject ("ADODB.Command")
	Set cmdProc.ActiveConnection = objConnection
	cmdProc.CommandText = "sp_RetrieveClassPrices"
	cmdProc.CommandType = adCmdStoredProc
    blnGomer = Session("UserID") = g_GomerBroker
    cmdProc.Parameters.Append(cmdProc.CreateParameter("@Gomer", adBoolean, adParamInput, 1, blnGomer))
    Set objRecordSet = cmdProc.Execute()

    Do While Not objRecordSet.EOF
        ClassPriceAdd objClassPrices, objRecordSet("ClassName").Value, objRecordSet("ClassPrice").Value
		objRecordSet.MoveNext
	Loop

	Set cmdProc = Nothing

End Sub

Sub RetrieveTextbookPrices(objConnection)

	Set cmdProc = Server.CreateObject ("ADODB.Command")
	Set cmdProc.ActiveConnection = objConnection
	cmdProc.CommandText = "sp_RetrieveTextbookPrices"
	cmdProc.CommandType = adCmdStoredProc
    Set objRecordSet = cmdProc.Execute()

    Do While Not objRecordSet.EOF
        TextbookPriceAdd objTextbookPrices, objRecordSet("Title").Value, "Price=" & objRecordSet("Price").Value & "&" & "USPSShipping=" & objRecordSet("USPSShipping").Value
		objRecordSet.MoveNext
	Loop

	Set cmdProc = Nothing

End Sub
	
sub Main (objConnection)
	
	strUserID = Session("UserID")
	strTemplate = "\Broker\main.tpl"
	intResult = VN_INT_OK
	strErrorMessage = ""
	strAction = Request ("action")
	strType = Request ("type")

	ClassItemsInitial objBasket, "BrokerBasket"
	PackagesInitial objConnection, strUserID, objPackages

    ClassPriceInitial objClassPrices, "ClassPrices"
    TextbookPriceInitial objTextbookPrices, "TextbookPrices"
    RetrieveClassPrices(objConnection)
    RetrieveTextbookPrices(objConnection)
    BK_LoadPrices objConnection

    strXMLFile = g_PhysicalUploadFilesPath & "\Brokers\" & strUserID & ".xml"
    dblClassTotal = 0
	dblSHTotal = 0
	dblPayTotal = 0
	dblBalance = GetBalance (objConnection, strUserID)
	
	select case strAction
        
		case "add"
			if not ValidateAccount (objConnection, g_intSecurityLevel) then
				if objConnection.State = adStateOpen then
					objConnection.Close
					set objConnection = Nothing
				else
					set objConnection = Nothing
				end if
				Response.Redirect (g_strPublicURL & "/Broker/Login.asp")
			end if
            
			if strType = "balance" then
				strErrorMessage = RequestVariables (objConnection, strPayTotal)
                
				if Len (strErrorMessage) = 0 then
					dblPayTotal = CDbl (strPayTotal)
					intResult = OrderBalanceDataAdd(objConnection, strUserID, strOrderID, dblPayTotal)
				end if
			else
				' Package rules (S1: 3 courses incl. Principles + Practice; B1: 5 courses)
				if Len (BK_CartError (objBasket)) > 0 then
					Session ("BW_Error") = Server.HTMLEncode (BK_CartError (objBasket))
					objConnection.Close
					Response.Redirect "BrokerWizard.asp?step=review"
				end if
				intResult = OrderDataAdd(objConnection, strUserID, strOrderID, objBasket, objPackages, strXMLFile, dblClassTotal, dblSHTotal, dblBalance, dblPayTotal)
				if intResult = VN_INT_ADD and dblPayTotal = 0 then
					strOrderStatus = "1"
					intResult = VN_INT_SET
				end if
			end if
        
		case "merchant"
			strUserID = Left (X32ToHex (Request ("x_cust_id")), 23) & "B"
			strOrderID = Left (X32ToHex (Request ("x_invoice_num")), 23) & "B"
			strBillFirstName = Request ("x_first_name")
			strBillLastName = Request ("x_last_name")
			strBillAddress = Request ("x_address")
			strBillCity = Request ("x_city")
			strBillStateID = Request ("x_state")
			strBillZipCode = Request ("x_zip")
			strShipFirstName = Request ("x_ship_to_first_name")
			strShipLastName = Request ("x_ship_to_last_name")
			strShipAddress = Request ("x_ship_to_address")
			strShipCity = Request ("x_ship_to_city")
			strShipStateID = Request ("x_ship_to_state")
			strShipZipCode = Request ("x_ship_to_zip")
			strPhone = Request ("x_phone")
			strEmail = Request ("x_email")
			strTransactionID = Request ("x_trans_id")
			strOrderStatus = Request ("x_response_code")
			strOrderResponseDescription = Request ("x_response_reason_text")
			strOrderAmount = Request ("x_amount")

			post_url = "https://secure.authorize.net/gateway/transact.dll"
			Set post_values = CreateObject("Scripting.Dictionary")
			post_values.CompareMode = vbTextCompare
						
			post_values.Add "x_login", "lumbleau1"
			post_values.Add "x_tran_key", "72Av9CeX63r699Dj"
						
			post_values.Add "x_delim_data", "TRUE"
			post_values.Add "x_delim_char", "|"
			post_values.Add "x_relay_response", "FALSE"
			post_values.Add "x_type", "AUTH_CAPTURE"
			post_values.Add "x_method", "CC"
			post_values.Add "x_card_num", Request ("x_card_num")
			post_values.Add "x_exp_date", Request ("x_exp_date")
			post_values.Add "x_amount", Request ("x_amount")
			post_values.Add "x_description", Request("x_description")
			post_values.Add "x_first_name", Request ("x_first_name")
			post_values.Add "x_last_name", Request ("x_last_name")
			post_values.Add "x_address", Request ("x_address")
			post_values.Add "x_city", Request ("x_city")
			post_values.Add "x_state", Request ("x_state")
			post_values.Add "x_zip", Request ("x_zip")

			'This section takes the input fields and converts them to the proper format for an http post
			post_string = ""
						
			For Each Key In post_values
				post_string = post_string & Key & "=" & Server.URLEncode(post_values(Key)) & "&"
			Next
						
			post_string = Left(post_string,Len(post_string)-1)
						
			'We use xmlHTTP to submit the input values and record the response
			Dim Kentrequest, post_response
			Set Kentrequest = Server.CreateObject("Microsoft.XMLHTTP")
				Kentrequest.open "POST", post_url, false
				Kentrequest.send post_string
				post_response = Kentrequest.responseText
			Set xml = nothing
						
			'the response string is broken into an array using the specified delimiting character
			response_array = split(post_response, post_values("x_delim_char"), -1)
						
			strOrderStatus = response_array(0)
			strResponseReasonText = response_array(3)

			strMoreErrorStuff = ""
			If strResponseReasonText <> "" Then
				strMoreErrorStuff = strResponseReasonText & "<br>"
			End If

			if IsNumeric (strOrderAmount) then
				dblPayTotal = CDbl (strOrderAmount)
			else
				dblPayTotal = 0
			end if
			if Len (strUserID) > 0 then
				Session ("UserID") = strUserID
				intResult = BrokerGet(objConnection, strUserID, "", "", strFirstName, strLastName, strEMail, "", strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, "", "")
			end if

			if intResult = VN_INT_GET then intResult = VN_INT_SET
        
		case else
			strClassID = Request ("ClassID")
			if not ValidateAccount (objConnection, g_intSecurityLevel) then
				if objConnection.State = adStateOpen then
					objConnection.Close
					set objConnection = Nothing
				else
					set objConnection = Nothing
				end if
				Response.Redirect (g_strPublicURL & "/Broker/Login.asp")
			end if
	end select

	select case intResult
		case VN_INT_ADD
			strTemplate = "\Broker\ssl.tpl"
			strHeader = "Payment"

			BrokerGet objConnection, strUserID, "", "", strFirstName, strLastName, strEMail, "", strAddress1, strAddress2, strCity, strStateID, strZipCode, strPhone, "", ""
			strBodyContent = CreateMerchantForm (objConnection, strOrderID, strUserID, strFirstName, strLastName, strAddress1, strCity, strStateID, strZipCode, strPhone, strEmail, strBillFirstName, strBillLastName, strBillAddress, strBillCity, strBillStateID, strBillZipCode, strShipFirstName, strShipLastName, strShipAddress, strShipCity, strShipStateID, strShipZipCode, dblPayTotal, strType)
		case VN_INT_SET
			strTemplate = "\Broker\ssl.tpl"
			select case strOrderStatus
				case "1"
					dim strSQL, objRecordSet
					strSQL = "SELECT Amount, BalanceUsed FROM BrokerOrders WHERE IsSuccessful = 0 AND OrderID = " & StrToDB (strOrderID)
					set objRecordSet = RecordSetOpen (objConnection, strSQL, "", "", "", "")
					if Err.Number <> 0 then exit sub
					if not objRecordSet.EOF then
						if strType = "balance" then
							dblPayTotal = objRecordSet ("Amount")
							objRecordSet.Close
							strSQL = "SELECT Balance FROM Brokers WHERE Balance IS NULL AND UserID = " & StrToDB (strUserID)
							if IsEOF (objConnection, strSQL) then
								strSQL = "UPDATE Brokers SET Balance = Balance + " & NumberToDB (dblPayTotal) & " WHERE UserID = " & StrToDB (strUserID)
							else
								strSQL = "UPDATE Brokers SET Balance = " & NumberToDB (dblPayTotal) & " WHERE UserID = " & StrToDB (strUserID)
							end if
							ConnectionExecuteSQL objConnection, strSQL
							if Err.Number <> 0 then exit sub
							strHistoryID = GenerateUID ("H")
							strSQL = "SELECT HistoryID FROM BrokerBalanceHistory WHERE HistoryID = " & StrToDB (strHistoryID)
							if IsEOF (objConnection, strSQL) then
								if Err.Number <> 0 then exit sub

                                'BEFORE I FIXED THIS, THE BROKERID WAS WRITTEN TO BOTH THE USERID AND BROKERID FIELDS IN THE DATABASE
								strSQL = "INSERT INTO BrokerBalanceHistory (HistoryID, UserID, [Date], BrokerID, Type, EntryType, Amount) VALUES (" & StrToDB (strHistoryID) & ", " & StrToDB (strStudentUserID) & ", GETDATE (), " & StrToDB(strUserID) & ", 'Balance Purchase', 'Broker', " & NumberToDB (dblPayTotal) & ")"
								ConnectionExecuteSQL objConnection, strSQL
								if Err.Number <> 0 then exit sub
							end if
						else
							dblBalanceUsed = Var2Str (objRecordSet ("BalanceUsed"))
							objRecordSet.Close
							if Len (dblBalanceUsed) > 0 then
								dblBalanceUsed = CDbl (dblBalanceUsed)
							else
								dblBalanceUsed = 0
							end if
							strSQL = "SELECT OrderID, UserID, IsSuccessful FROM Orders WHERE BrokerOrderID = " & StrToDB (strOrderID)
							set objRecordSet = RecordSetOpen (objConnection, strSQL, "", "", "", "")
							if Err.Number <> 0 then exit sub
							do while Not objRecordSet.EOF
								strStudentOrderID = Var2Str (objRecordSet ("OrderID"))
								strStudentUserID = Var2Str (objRecordSet ("UserID"))
								strIsSuccessful = Var2Str (objRecordSet ("IsSuccessful"))
								if strIsSuccessful = "0" then
									strSQL = "UPDATE Orders SET IsSuccessful = 1, Processed = GETDATE (), TransactionID = " & StrToDB (strTransactionID) & " WHERE OrderID = " & StrToDB (strStudentOrderID)
									ConnectionExecuteSQL objConnection, strSQL
									if Err.Number <> 0 then exit sub
									dim cmdProc	
									Set cmdProc = Server.CreateObject("ADODB.Command")
									Set cmdProc.ActiveConnection = objConnection
									cmdProc.CommandText = "sp_OrderWriteToAllSession"
									cmdProc.CommandType = adCmdStoredProc
									cmdProc.Parameters.Append (cmdProc.CreateParameter ("@result", adInteger, adParamReturnValue, 1, intResult))
									cmdProc.Parameters.Append (cmdProc.CreateParameter ("@UserID", adVarChar, adParamInput, 24, strStudentUserID))
									cmdProc.Parameters.Append (cmdProc.CreateParameter ("@OrderID", adVarChar, adParamInput, 24, strStudentOrderID))
									cmdProc.Execute null, objRecordSet, adCmdStoredProc
									Set cmdProc = Nothing
								end if
								objRecordSet.MoveNext
							loop
							objRecordSet.Close


                            'Gomer broker has unlimited balance, so it never decreases
                            If Session("UserID") <> g_GomerBroker Then
							    strSQL = "UPDATE Brokers SET Balance = Balance - " & NumberToDB (dblBalanceUsed) & " WHERE UserID = " & StrToDB (strUserID)
							    ConnectionExecuteSQL objConnection, strSQL
							    if Err.Number <> 0 then exit sub
                            End If


							if CDbl (dblBalanceUsed) > 0 then
								strHistoryID = GenerateUID ("H")
								strSQL = "SELECT HistoryID FROM BrokerBalanceHistory WHERE HistoryID = " & StrToDB (strHistoryID)
								if IsEOF (objConnection, strSQL) then
									if Err.Number <> 0 then exit sub
                                    
                                    'BEFORE I FIXED THIS, THE BROKERID WAS WRITTEN TO BOTH THE USERID AND BROKERID FIELDS IN THE DATABASE
									strSQL = "INSERT INTO BrokerBalanceHistory(HistoryID, UserID, [Date], BrokerID, Type, EntryType, Amount) VALUES (" & StrToDB (strHistoryID) & ", " & StrToDB (strStudentUserID) & ", GETDATE (), " & StrToDB (strUserID) & ", 'Class Purchase', 'Broker', -" & NumberToDB (dblBalanceUsed) & ")"
									ConnectionExecuteSQL objConnection, strSQL
									if Err.Number <> 0 then exit sub
								end if
							end if
						end if
						strSQL = "UPDATE BrokerOrders SET IsSuccessful = 1, Processed = GETDATE (), TransactionID = " & StrToDB (strTransactionID) & " WHERE OrderID = " & StrToDB (strOrderID)
						ConnectionExecuteSQL objConnection, strSQL
						if Err.Number <> 0 then exit sub
					end if
					If strType = "balance" Then
						strHeader = "Balance added"
					Else
						strHeader = "Order placed"
					End If
					strBodyContent = "<section class=""pl-panel co-done"">" & _
						"<span class=""pl-icon"">" & PL_Icon("check") & "</span>" & _
						"<h2 class=""pl-h2"">Thank you! Your order was successful.</h2>" & _
						"<p class=""pl-muted"">Your receipt is ready to print or save.</p>" & _
						"<p class=""pl-hero-actions"">" & _
							"<a class=""pl-btn"" href=""" & g_strPublicURL & "/Broker/OrderView.asp?OrderID=" & strOrderID & """ target=""_blank"">View printable receipt</a> " & _
							"<a class=""pl-btn pl-btn-secondary"" href=""Index.asp"">Back to home</a>" & _
						"</p></section>"
				case "2", "3", "4"
					strHeader = "Payment"
					if Len (strOrderResponseDescription & "") = 0 then strOrderResponseDescription = strResponseReasonText
					strBodyContent = OR_Alert ("<b>This transaction has been declined.</b> " & Server.HTMLEncode (strOrderResponseDescription & "")) &_
						CreateMerchantForm (objConnection, strOrderID, strUserID, strFirstName, strLastName, strAddress1, strCity, strStateID, strZipCode, strPhone, strEmail, strBillFirstName, strBillLastName, strBillAddress, strBillCity, strBillStateID, strBillZipCode, strShipFirstName, strShipLastName, strShipAddress, strShipCity, strShipStateID, strShipZipCode, dblPayTotal, strType)
				case else
					strBodyContent = OR_Alert (VN_STR_UNKNOWN_ERROR)
			end select
		case VN_INT_OK
            If strType = "balance" Then
                strHeader = "Add to your balance"
                strBodyContent = OR_Alert(strErrorMessage) &_
					GetBalanceOrderData(objConnection, strUserID, strPayTotal)
            Else
                ' Orders are built in the order wizard now (GetOrderData is kept but no longer shown)
                objConnection.Close
                Response.Redirect "BrokerWizard.asp?step=review"
			end if
		case else
			strBodyContent = OR_Alert (VN_STR_UNKNOWN_ERROR)
	end select
		
	If Len (strHeader & "") = 0 Then strHeader = "Payment"
	OR_RenderPage strHeader, "", strBodyContent, strFirstName, strLastName
	objConnection.Close
end sub
	
Global "Main (objConnection)", false
	
%>

<!-- #include file="Includes/end.asp" -->
