<%
'Shared sub-menu for the Edit Broker pages (Edit / Packages / Products / Prices / View Broker)
Function BrokerSubMenu(strUserID, strEMail, strPassword, strBackUrl)
    Dim strBack, strQS
    If Len(strBackUrl) > 0 Then
        strBack = "Brokers.asp?" & strBackUrl
    Else
        strBack = "Brokers.asp?sortup=2"
    End If
    strQS = "UserID=" & Server.URLEncode(strUserID) & "&BackUrl=" & Server.URLEncode(strBackUrl)

    BrokerSubMenu = CreateSubMenu( _
        Chr(171) & " Back", strBack, _
        "Broker Details", "BrokerEdit.asp?" & strQS, _
        "View / Edit Packages", "BrokerPackages.asp?" & strQS, _
        "Products", "BrokerEdit.asp?view=products&" & strQS, _
        "Prices", "BrokerEdit.asp?view=prices&" & strQS, _
        "View Broker", "FrameSet.asp?action=login&area=broker&Login=" & strEMail & "&Password=" & strPassword)
End Function
%>
