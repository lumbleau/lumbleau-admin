<%
sub ClassItemsDeleteAll (objClasses, strVariableName)
	objClasses.RemoveAll
	set Session (strVariableName) = objClasses
end sub
	
sub ClassItemDelete (objClasses, strClassID)
	if objClasses.Exists (strClassID) then
		objClasses.Remove (strClassID)
	end if
end sub
	
sub ClassItemsInitial (objClasses, strVariableName)
	if IsObject (Session (strVariableName)) then
		set objClasses = Session (strVariableName)
	else
		set Session (strVariableName) = CreateObject("Scripting.Dictionary")
		set objClasses = Session (strVariableName)
	end if
end sub

sub ClassItemAdd (objClasses, strClassID, strClassOptions)
	if Len (strClassID) > 0 then
		if objClasses.Exists (strClassID) then
			objClasses.Item (strClassID) = strClassOptions
		else
			objClasses.Add strClassID, strClassOptions
		end if
	end if
end sub
	
sub ClassItemSet (objClasses, strClassID, strClassOptions)
	if Len (strClassID) > 0 then
		if objClasses.Exists (strClassID) then
			objClasses.Item (strClassID) = strClassOptions
		end if
	end if
end sub
	
sub ClassItemGet (objClasses, strClassID, strClassOptions)
	if objClasses.Exists (strClassID) then
		strClassOptions = objClasses.Item (strClassID)
	else
		strClassOptions = ""
	end if
end sub
	
function ClassItemListGet (objClasses, objPackages)
	dim objKeys, i, strClasses
	strClasses = ""
	objKeys = objClasses.Keys
	for i = 0 to objClasses.Count - 1
		if objPackages.Exists (objKeys (i)) then
			strClassID = GetValueByParamName (objPackages (objKeys (i)), "ClassID")
			if Len (strClasses) > 0 then strClasses = strClasses & ", "
			strClasses = strClasses & strClassID
		end if
	next
	ClassItemListGet = strClasses
end function


'Class price dictionary
Sub ClassPriceInitial(objClassPrices, strVariableName)

    If IsObject(Session(strVariableName)) Then
        Set objClassPrices = Session(strVariableName)
        objClassPrices.RemoveAll
    Else
        Set Session(strVariableName) = CreateObject("Scripting.Dictionary")
        Set objClassPrices = Session(strVariableName)
    End If

End Sub

Sub ClassPriceAdd(objClassPrices, strClassName, strClassPrice)
	If Len(strClassName) > 0 then
		objClassPrices.Item(strClassName) = strClassPrice
	End If
End Sub

'Textbook price dictionary
Sub TextbookPriceInitial(objTextbookPrices, strVariableName)

    If IsObject(Session(strVariableName)) Then
        Set objTextbookPrices = Session(strVariableName)
        objTextbookPrices.RemoveAll
    Else
        Set Session(strVariableName) = CreateObject("Scripting.Dictionary")
        Set objTextbookPrices = Session(strVariableName)
    End If

End Sub

Sub TextbookPriceAdd(objTextbookPrices, strTitle, strParameters)
	If Len(strTitle) > 0 then
		objTextbookPrices.Item(strTitle) = strParameters
	End If
End Sub



Sub PackagesInitial (objConnection, strUserID, objPackages)

	set objPackages = CreateObject("Scripting.Dictionary")

    'Agent Courses
	objPackages.Add "1_1", "ClassID=0a99f2877e450b089de630ac&Price=" & FormatNumber(50, 2) & "&Principles=1&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Principles"
	objPackages.Add "1_2", "ClassID=2defbda27e360a09a9dc95ec&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Practice"
	objPackages.Add "1_3", "ClassID=357fbc2d7ea515100494040c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Finance"
	objPackages.Add "1_4", "ClassID=3ac5d9417e790510f7aabdcc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Appraisal"


    'New Legal Aspects
	objPackages.Add "1_5", "ClassID=2a355dcb7eab051313f5b86c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate"
    'Old Legal Aspects
	'objPackages.Add "1_5", "ClassID=29275b827e3510085bd0827c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate"


	objPackages.Add "1_6", "ClassID=162521d47e230a0a306c327c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Economics"
	objPackages.Add "1_7", "ClassID=288ac58c7e4a010ccd4d581c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Escrow"
	objPackages.Add "1_8", "ClassID=36bda8e07e341e069a714ddc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Property Management"
	objPackages.Add "1_9", "ClassID=03a5d1897ea4160eaa34e01c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Mortgage Lending"
	objPackages.Add "1_10", "ClassID=19e0fa377de10d09574794fc&Price=" & FormatNumber(100, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=1&ClassName=Salesperson College Equivalent Courses"

    'Broker Courses
	objPackages.Add "3_1", "ClassID=1d02f4df7d4a0d0a1f4dd26c&Price=" & FormatNumber(100, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=1&ClassName=Broker Exam Passing Course - Package"
    'objPackages.Add "3_1", "ClassID=19e0fa937de10d0ae206a89c&Price=" & FormatNumber(100, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Broker Exam Passing Course - Package"

	objPackages.Add "3_10", "ClassID=0a99f2877e450b089de630ac&Price=" & FormatNumber(50, 2) & "&Principles=1&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Principles"
	objPackages.Add "3_2", "ClassID=2defbda27e360a09a9dc95ec&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Practice"
	objPackages.Add "3_3", "ClassID=357fbc2d7ea515100494040c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Finance"
	objPackages.Add "3_4", "ClassID=3ac5d9417e790510f7aabdcc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Appraisal"

    'New Legal Aspects
	objPackages.Add "3_5", "ClassID=2a355dcb7eab051313f5b86c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate"
    'Old Legal Aspects
	'objPackages.Add "3_5", "ClassID=29275b827e3510085bd0827c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate"

	objPackages.Add "3_6", "ClassID=162521d47e230a0a306c327c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Economics"
	objPackages.Add "3_7", "ClassID=288ac58c7e4a010ccd4d581c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Escrow"
	objPackages.Add "3_8", "ClassID=36bda8e07e341e069a714ddc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Property Management"
	'objPackages.Add "3_9", "ClassID=33f0fef57d811107d64967cc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Loan Brokering Course"
    objPackages.Add "3_9", "ClassID=03a5d1897ea4160eaa34e01c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Mortgage Lending"



    'Individual Courses
	objPackages.Add "3_10i", "ClassID=0a99f2877e450b089de630ac&Price=" & FormatNumber(50, 2) & "&Principles=1&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Principles-Individual"
	objPackages.Add "3_2i", "ClassID=2defbda27e360a09a9dc95ec&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Practice-Individual"
	objPackages.Add "3_3i", "ClassID=357fbc2d7ea515100494040c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Finance-Individual"
	objPackages.Add "3_4i", "ClassID=3ac5d9417e790510f7aabdcc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Appraisal-Individual"
    'New Legal Aspects
	objPackages.Add "3_5i", "ClassID=2a355dcb7eab051313f5b86c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate-Individual"
    'Old Legal Aspects
	'objPackages.Add "3_5i", "ClassID=29275b827e3510085bd0827c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate-Individual"
	objPackages.Add "3_6i", "ClassID=162521d47e230a0a306c327c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Economics-Individual"
	objPackages.Add "3_7i", "ClassID=288ac58c7e4a010ccd4d581c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Escrow-Individual"
	objPackages.Add "3_8i", "ClassID=36bda8e07e341e069a714ddc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Property Management-Individual"
	'objPackages.Add "3_9i", "ClassID=33f0fef57d811107d64967cc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Loan Brokering Course-Individual"
    objPackages.Add "3_9i", "ClassID=03a5d1897ea4160eaa34e01c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Mortgage Lending-Individual"


	objPackages.Add "0a99f2877e450b089de630ac", "ClassID=0a99f2877e450b089de630ac&Price=" & FormatNumber(50, 2) & "&Principles=1&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Principles"
	objPackages.Add "2defbda27e360a09a9dc95ec", "ClassID=2defbda27e360a09a9dc95ec&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Practice"
	objPackages.Add "357fbc2d7ea515100494040c", "ClassID=357fbc2d7ea515100494040c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Finance"
	objPackages.Add "3ac5d9417e790510f7aabdcc", "ClassID=3ac5d9417e790510f7aabdcc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Appraisal"
    'New Legal Aspects
	objPackages.Add "2a355dcb7eab051313f5b86c", "ClassID=2a355dcb7eab051313f5b86c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate"
    'Old Legal Aspects
	'objPackages.Add "2a355dcb7eab051313f5b86c", "ClassID=29275b827e3510085bd0827c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate"
	objPackages.Add "162521d47e230a0a306c327c", "ClassID=162521d47e230a0a306c327c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Economics"
	objPackages.Add "288ac58c7e4a010ccd4d581c", "ClassID=288ac58c7e4a010ccd4d581c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Escrow"
	objPackages.Add "36bda8e07e341e069a714ddc", "ClassID=36bda8e07e341e069a714ddc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Property Management"
	'objPackages.Add "33f0fef57d811107d64967cc", "ClassID=33f0fef57d811107d64967cc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Loan Brokering Course"
    objPackages.Add "03a5d1897ea4160eaa34e01c", "ClassID=03a5d1897ea4160eaa34e01c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Mortgage Lending"

    objPackages.Add "19e0fa377de10d09574794fc", "ClassID=19e0fa377de10d09574794fc&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Salesperson College Equivalent Courses"

    objPackages.Add "19e0fa937de10d0ae206a89c", "ClassID=19e0fa937de10d0ae206a89c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Broker Exam Passing Course - Package"
	objPackages.Add "1d02f4df7d4a0d0a1f4dd26c", "ClassID=1d02f4df7d4a0d0a1f4dd26c&Price=" & FormatNumber(100, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=1&ClassName=Broker Exam Passing Course - Package"




	objPackages.Add "0a99f2877e450b089de630ac-Individual", "ClassID=0a99f2877e450b089de630ac-Individual&Price=" & FormatNumber(50, 2) & "&Principles=1&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Principles-Individual"
	objPackages.Add "2defbda27e360a09a9dc95ec-Individual", "ClassID=2defbda27e360a09a9dc95ec-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Practice-Individual"
	objPackages.Add "357fbc2d7ea515100494040c-Individual", "ClassID=357fbc2d7ea515100494040c-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Finance-Individual"
	objPackages.Add "3ac5d9417e790510f7aabdcc-Individual", "ClassID=3ac5d9417e790510f7aabdcc-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Appraisal-Individual"
    'New Legal Aspects
	objPackages.Add "2a355dcb7eab051313f5b86c-Individual", "ClassID=2a355dcb7eab051313f5b86c-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate-Individual"
    'Old Legal Aspects
	'objPackages.Add "2a355dcb7eab051313f5b86c-Individual", "ClassID=29275b827e3510085bd0827c-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Legal Aspects of Real Estate-Individual"
	objPackages.Add "162521d47e230a0a306c327c-Individual", "ClassID=162521d47e230a0a306c327c-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Real Estate Economics-Individual"
	objPackages.Add "288ac58c7e4a010ccd4d581c-Individual", "ClassID=288ac58c7e4a010ccd4d581c-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Escrow-Individual"
	objPackages.Add "36bda8e07e341e069a714ddc-Individual", "ClassID=36bda8e07e341e069a714ddc-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Property Management-Individual"
	'objPackages.Add "33f0fef57d811107d64967cc-Individual", "ClassID=33f0fef57d811107d64967cc-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Loan Brokering Course-Individual"
    objPackages.Add "03a5d1897ea4160eaa34e01c-Individual", "ClassID=03a5d1897ea4160eaa34e01c-Individual&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Mortgage Lending-Individual"


    'Textbooks
	objPackages.Add "P1", "BookID=3f87dd517dd8060a77e03bdc&Price=" & FormatCurrency(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Lumbleau Exam-Passing Workbook"
	objPackages.Add "P2", "BookID=3f87dd517dd8060a717da24c&Price=" & FormatCurrency(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Real Estate Principles Textbook"
	objPackages.Add "P3", "BookID=3dc125107d5915069338573c&Price=" & FormatCurrency(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Real Estate Practice Textbook"
	objPackages.Add "P4", "BookID=3dc125107d591506972a13bc&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Real Estate Finance Textbook"
	objPackages.Add "P5", "BookID=3dc3a0e27d5b1e05c594ef0c&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Real Estate Appraisal Textbook"
	objPackages.Add "P6", "BookID=3dc125107d5915068c1b3c8c&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Real Estate Economics Textbook"
	objPackages.Add "P7", "BookID=3dc125107d591506904431bc&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Real Estate Law Textbook"
	objPackages.Add "P8", "BookID=3dc3a0e27d5b1e05c401f78c&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Loan Brokering Textbook"
	objPackages.Add "P9", "BookID=3dc125107d5915069a0895cc&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Property Management Textbook"
	objPackages.Add "P10", "BookID=3dc125107d591506953258bc&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Escrow Textbook"

    'Continuing Education
	objPackages.Add "CE", "ClassID=191c39cb7de20c0ef6fea12c&Price=" & FormatNumber(50, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Continuing Education"
	objPackages.Add "CEBook", "BookID=058cf7177e57040cb703a59c&Price=" & FormatNumber(59, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&BookTitle=Continuing Education Textbook"

	'objPackages.Add "DisclosureObligations", "ClassID=006ff55f7e911b0ebd0020bc&Price=" & FormatNumber(25, 2) & "&Principles=0&Textbook=0&Workbook=0&DVD=0&SuccessStreaming=0&PassingStreaming=0&ClassName=Disclosure Obligations"
		

	' Prices set in master admin (Edit Broker > Prices), table BrokerPrices:
	'   this broker's own price > default for all brokers ('*') > the built-in prices above
	ApplyBrokerPrices objConnection, strUserID, objPackages

end sub

'==============================================================================
' Applies prices from table BrokerPrices to the list built in PackagesInitial.
' Defaults ('*') are applied first, then this broker's own prices, so the
' broker's own price wins. If the table doesn't exist yet, nothing changes.
'==============================================================================
sub ApplyBrokerPrices (objConnection, strUserID, objPackages)
	dim strSQL, objRS, strPackageID, strOptions
	on error resume next
	Err.Clear
	strSQL = "SELECT PackageID, Price, CASE WHEN BrokerID = '*' THEN 0 ELSE 1 END AS IsBrokerOwn FROM BrokerPrices WHERE BrokerID = '*'"
	if Len (strUserID & "") > 0 then strSQL = strSQL & " OR BrokerID = " & StrToDB (strUserID & "")
	strSQL = strSQL & " ORDER BY IsBrokerOwn"
	set objRS = RecordSetOpen (objConnection, strSQL, "", "", "", "")
	if Err.Number <> 0 then
		Err.Clear
		exit sub
	end if
	do while not objRS.EOF
		strPackageID = Var2Str (objRS ("PackageID"))
		if objPackages.Exists (strPackageID) and not IsNull (objRS ("Price")) then
			strOptions = objPackages (strPackageID)
			UpdateQueryString strOptions, "Price", FormatNumber (objRS ("Price"), 2, -1, 0, 0)
			objPackages (strPackageID) = strOptions
		end if
		objRS.MoveNext
	loop
	objRS.Close
	set objRS = Nothing
	Err.Clear
end sub
	
function GetBalance (objConnection, strUserID)
	dim strSQL, objRecordSet
	strSQL = "SELECT Balance FROM Brokers WHERE Balance IS NOT NULL AND UserID = " & StrToDB (strUserID)
	set objRecordSet = RecordSetOpen (objConnection, strSQL, "", "", "", "")
	if not objRecordSet.Eof then
		GetBalance = objRecordSet ("Balance")
	else
		GetBalance = 0
	end if
	objRecordSet.Close
	set objRecordSet = Nothing
end function
%>