<%
If Session("adminLoggedIn") = False Then
Response.Redirect "../unauth.htm"
End If

DSN = "DSN=Eatz;userid=;"
	Set Conn = server.createobject("ADODB.Connection")
	Conn.open DSN

If Request.Form("MassActivate") = "Mass Activate" Then
	For x = 1 to Request.Form("activate_emp").Count
		Conn.Execute("UPDATE TblEmployee SET Active = True WHERE EmployeeID = " & CLng(Request.Form("activate_emp")(x)))
	Next
End If

Set RSStore = server.createobject("ADODB.Recordset")
	Store = "SELECT StoreDescription FROM TblStore Where NOT StoreID = 18 AND NOT StoreID = 14 AND NOT StoreID = 12 AND NOT StoreID = 21 AND NOT StoreID = 17 ORDER BY StoreDescription"
	RSStore.Open Store, Conn

	'AND NOT StoreID = 34

If NOT IsEmpty(Request.form("GO")) Then
	Set RSStoreSelect = server.createobject("ADODB.Recordset")
		StoreSelect = "SELECT Storenumber, StoreDescription FROM TblStore where Storedescription = '" & Request.form("Store") & "' "
	RSStoreselect.Open Storeselect, Conn
Session("EmpStoreNumber") = RSStoreselect("Storenumber")
Session("StoreDescription") = RSStoreselect("Storedescription")

If Not ISEmpty(Session("EmpStoreNumber")) Then
If Request.Form("SortOrder") = "Empnum" Then
			Set RSEmp = Server.CreateObject("ADODB.Recordset")
			Employee = "SELECT employeeID, EmployeeNumber, DeptID, DeptID1, EmployeeNameLast, EmployeeNameFirst, RateofPay, Active, Temporary " _
			&"FROM TblEmployee WHERE StoreNumber = " & Session("EmpStoreNumber") & " AND Active = True AND Temporary = False ORDER by EmployeeNumber"
		RSEmp.Open Employee, Conn
End If
If Request.form("SortOrder") = "alpha" Then
	Set RSEmp = Server.CreateObject("ADODB.Recordset")
			Employee = "SELECT employeeID, EmployeeNumber, DeptID, DeptID1, EmployeeNameLast, EmployeeNameFirst, RateofPay, Active, Temporary " _
			&"FROM TblEmployee WHERE StoreNumber = " & Session("EmpStoreNumber") & " AND Active = True AND Temporary = False ORDER by EmployeeNameLast"
		RSEmp.Open Employee, Conn
SortOrder = 1
End If
If Request.form("SortOrder") = "DeptAlpha" Then
	Set RSEmp = Server.CreateObject("ADODB.Recordset")
			Employee = "SELECT employeeID, EmployeeNumber, DeptID, DeptID1, EmployeeNameLast, EmployeeNameFirst, RateofPay, Active " _
			&"FROM TblEmployee WHERE StoreNumber = " & Session("EmpStoreNumber") & " AND Active = True AND Temporary = False ORDER by DeptID, EmployeeNameLast "
		RSEmp.Open Employee, Conn
End If
If Request.form("SortOrder") = "PayAlpha" Then
	Set RSEmp = Server.CreateObject("ADODB.Recordset")
			Employee = "SELECT employeeID, EmployeeNumber, DeptID, DeptID1, EmployeeNameLast, EmployeeNameFirst, RateofPay, Active " _
			&"FROM TblEmployee WHERE StoreNumber = " & Session("EmpStoreNumber") & " AND Active = True AND Temporary = False ORDER by RateofPay, EmployeeNameLast "
		RSEmp.Open Employee, Conn
end if
If Request.form("SortOrder") = "Inactive" Then
	Set RSEmp = Server.CreateObject("ADODB.Recordset")
			Employee = "SELECT employeeID, EmployeeNumber, DeptID, DeptID1, EmployeeNameLast, EmployeeNameFirst, RateofPay, Active " _
			&"FROM TblEmployee WHERE StoreNumber = " & Session("EmpStoreNumber") & " AND Active = False AND Temporary = False ORDER by RateofPay, EmployeeNameLast "
		RSEmp.Open Employee, Conn
end if
Records = True

End If
End If
If Not ISEmpty(Request.QueryString("SortOrder")) Then
If Request.QueryString("SortOrder") = 1 Then
	Set RSEmp = Server.CreateObject("ADODB.Recordset")
			Employee = "SELECT employeeID, EmployeeNumber, DeptID, DeptID1, EmployeeNameLast, EmployeeNameFirst, RateofPay, Active, Temporary " _
			&"FROM TblEmployee WHERE StoreNumber = " & Session("EmpStoreNumber") & " AND Active = True AND Temporary = False ORDER by EmployeeNameLast"
		RSEmp.Open Employee, Conn
SortOrder = 1
End If
Records = True

End If
%>

<html>

<head>
<title>Eatz Enterprises - Admin - View Employee Info</title>
<meta name="GENERATOR" content="Microsoft FrontPage 5.0">
<style type="text/css">BODY {
	MARGIN-TOP: 0px; MARGIN-LEFT: 0px; FONT-FAMILY: arial,helvetica
}
TD {
	FONT-FAMILY: arial,helvetica
}
A {
	COLOR: #0033CC; TEXT-DECORATION: none
}
A:hover {
	COLOR: #0066FF; TEXT-DECORATION: underline
}
A:active {
	COLOR: #0066FF; TEXT-DECORATION: underline
}
.spec {
	BORDER-RIGHT: #9f9f9f 1px solid; BORDER-TOP: #9f9f9f 1px solid; BORDER-LEFT: #9f9f9f 1px solid; BORDER-BOTTOM: #9f9f9f 1px solid
}
TD.spectitle {
	BORDER-BOTTOM: #9f9f9f 1px solid
}
TD.speccontent
	BORDER-LEFT: #9f9f9f 1px solid; BORDER-BOTTOM: #9f9f9f 1px solid
}
</style>
</head>

<body topmargin="0" leftmargin="0" bgcolor="#FFFFFF">

<table border="0" cellpadding="0" cellspacing="0" width="795">
<tr>
<td bgcolor="#FFFFFF" width="5%" style="padding-left: 5"><img border="0" src="../images/ca.gif"></td>
<td bgcolor="#FFFFFF" width="95%" style="padding-right: 5"><p align="right"><b><font face="Arial" size="2"><a href="admin.asp">Return
  to Admin Page</a> <font face="Arial" size="3" color="#800000">| </font><font face="Arial" size="2" color="#800000"><a href="../Help.htm">Help</a></font>
  <font face="Arial" size="3" color="#800000">| </font><a href="../Loggedout.asp">Logout</a></font></b></td>
</tr>
<tr>
<td bgcolor="#800000" width="780" style="padding-left: 5" colspan="2" height="3"></td>
</tr>
</table>

<table border="0" cellpadding="0" cellspacing="0" width="795">
<tr>
<td width="100%" height="90"><img border="0" src="../images/title_a1.gif"></td>
</tr>
</table>

<table border="0" cellpadding="0" cellspacing="0" width="795">
  <tr>
    <td>
      <form method="POST" action="viewemployees.asp">
        <table border="0" cellpadding="0" cellspacing="0" width="795">
          <tr>
            <td colspan="2" width="793">
              <p align="center"><font face="Arial" size="2"><b>Select Store to
              Display</b></font></td>
          </tr>
          <tr>
            <td colspan="2" width="793">
              <p align="center"><select size="1" name="Store"><%
            do until RSStore.eof %>
            <option>
            <% Response.Write RSStore(0) %>
            </option>
            <%
            RSStore.movenext
            loop
            %>

                </select></p>
            </td>
          </tr>
          <tr>
            <td height="15" colspan="2" width="793"></td>
          </tr>
          <tr>
            <td colspan="2" width="793">
              <p align="center"><font face="Arial" size="2"><b>Sort Order</b></font></td>
          </tr>
          <tr>
            <td colspan="2" width="795" height="10">
            </td>
          </tr>
          <tr>
            <td colspan="2" width="795" height="10">
            <p align="center">
            </td>
          </tr>
          <tr>
            <td width="50%">
              <p align="right"><font face="Arial" size="2"><b>By Employee Number&nbsp;
              <input type="radio" value="Empnum" name="SortOrder"></b></font></td>
            <td width="50%"><input type="radio" name="SortOrder" value="PayAlpha"><font face="Arial" size="2"><b>&nbsp;
              By Rate of Pay &amp;
              Alphabetical</b></font></td>
          </tr>
          <tr>
            <td width="50%">
              <p align="right"><font face="Arial" size="2"><b>Alphabetical&nbsp;
              <input type="radio" name="SortOrder" value="alpha" checked></b></font></td>
            <td width="50%"><input type="radio" name="SortOrder" value="DeptAlpha"><font face="Arial" size="2"><b>&nbsp;
              By Department &amp;
              Alphabetical</b></font></td>
          </tr>
          <tr>
            <td width="397" height="5">
              <p align="right"><font face="Arial" size="2"><b>Show Only inactive
              employees&nbsp; <input type="radio" name="SortOrder" value="Inactive"></b></font>
            </td>
            <td width="396" height="5">
            </td>
          </tr>
          <tr>
            <td colspan="2" width="793" height="5">
            </td>
          </tr>
          <tr>
            <td colspan="2" width="793">
              <p align="center"><input type="submit" value="Submit" name="Go"></td>
          </tr>
        </table>
      </form>
    </td>
  </tr>
  <tr>
    <td></td>
  </tr>
</table>
<%If Records = True Then %>
<table border="0" cellpadding="0" cellspacing="0" width="795">
  <tr>
    <td width="100%" style="padding-left: 10px" height="21"></td>
  </tr>
  <tr>
    <td width="100%">
    <p align="center"><b><font face="Arial" size="2">Employee Listing for
    Store -&nbsp;<%Response.Write Session("StoreDescription")%>
<table width="795">
  <tr>
    <td width="100%" height="5">
      <p align="center"></td>
  </tr>
  <tr>
    <td width="100%" height="5">
    </td>
  </tr>
  <tr>
    <td width="100%" height="5">
<form method="POST" action="ViewEmployees.asp" webbot-action="--WEBBOT-SELF--">

  <p>&nbsp;</p>

  <div align="center">
    <center>
    <table border="0" cellpadding="0" cellspacing="0" width="750" style="border-collapse: collapse" bordercolor="#111111">
      <tr>
        <td width="75" align="center" style="border-bottom: 2 solid #800000"><font face="Arial" size="2" color="#800000"><b>Emp
          #</b></font></td>
        <td width="100" align="center" style="border-bottom: 2 solid #800000"><font face="Arial" size="2" color="#800000"><b>Dept
        # 1</b></font></td>
        <td width="100" align="center" style="border-bottom: 2 solid #800000"><b><font face="Arial" size="2"><font face="Arial" size="2" color="#800000">Dept
        # 2</font></td>
        <td width="300" align="center" style="border-bottom: 2 solid #800000"><font face="Arial" size="2" color="#800000"><b>Employee
          Name</b></font></td>
        <td width="75" align="center" style="border-bottom: 2 solid #800000"><font face="Arial" size="2" color="#800000"><b>Rate
          of Pay</b></font>&nbsp;</td>
        <td width="65" align="center" style="border-bottom: 2 solid #800000"><b><font face="Arial" size="2" color="#800000">Active</font></b></td>
        <td width="48" align="center" style="border-bottom: 2 solid #800000">&nbsp;</td>
        <% If Request.Form("SortOrder") = "Inactive" Then %>
        <td width="50" align="center" style="border-bottom: 2 solid #800000"><b><font face="Arial" size="2" color="#800000">Select</font></b></td>
        <% End If %>
      </tr>
     <%
     If Not RSEmp.eof Then
     Do until RSEmp.EOF %>

      <tr>
        <td width="75" align="center"><font face="Arial" size="2"><b><%Response.Write RSEmp("EmployeeNumber")%></b></font></td>
        <td width="100" align="center"><font face="Arial" size="2"><b><%Response.Write RSEmp("DeptID")%></b></font></td>
        <td width="100" align="center"><font face="Arial" size="2"><b><%Response.Write RSEmp("DeptID1")%></b></font></td>
        <td width="300" style="padding-left: 10"><b><font face="Arial" size="2"><%Response.Write RSEmp("EmployeeNameLast")%>,&nbsp;<%Response.write RSEmp("EmployeeNameFirst")%></font></b></td>
    </center>
        <td width="75"><font face="Arial" size="2"><b>
          <p align="center"><%Response.Write FormatCurrency(RSEmp("RateofPay") ,2)%></b></font>
          </td>
    </font>
    </b>
        <td width="65">
          <p align="center"><font face="Arial" size="2"><b>
         <% If RSEmp("Active") = True Then %>
           Active
           <%Else%>
			 Inactive</b></font>
			<%End If%>
 </td>
        <td width="48">
          <p align="center"><font face="Arial" size="2"><b><a href="EditEmployee.asp?EmpID=<%Response.Write RSEMP("Employeeid")%>&amp;Sortorder=<%Response.Write SortOrder%>">Edit</a></b></font>
          </td>
        <% If Request.Form("SortOrder") = "Inactive" Then %>
        <td width="50" align="center">
          <input type="checkbox" name="activate_emp" value="<%Response.Write RSEmp("EmployeeID")%>">
        </td>
        <% End If %>
      </tr>
  <b><font face="Arial" size="2">
    <center>
      <%RSEmp.Movenext
      Loop
		Else %>
 <tr>
        <td width="75" align="center">&nbsp;</td>
        <td width="100" align="center">&nbsp;</td>
        <td width="100" align="center">&nbsp;</td>
        <td width="300" style="padding-left: 10"><b><font face="Arial" size="2"><%Response.Write "No Employees to Display"%></font></b></td>
    </center>
        <td width="75"><font face="Arial" size="2"><b>
          <p align="center"></b></font>
          </td>
        <td width="65">
          </td>
        <td width="48">
          </td>
        <% If Request.Form("SortOrder") = "Inactive" Then %>
        <td width="50"></td>
        <% End If %>
      </tr>
    <center>

 <% End If%>
    </table>
    </center>
  </div>
  <% If Request.Form("SortOrder") = "Inactive" Then %>
    <p align="center">
    <input type="hidden" name="GO" value="Submit">
    <input type="hidden" name="Store" value="<%=Session("StoreDescription")%>">
    <input type="hidden" name="SortOrder" value="Inactive">
    <input type="submit" value="Mass Activate" name="MassActivate">
    </p>
  <% End If %>
</form>
    </font></b>
    </td>
  </tr>
  <tr>
    <td width="100%" height="5">
    <p align="center"><font face="Arial" size="2"><b><a href="AddNewEmp.asp">Add
    New Employee</a></b></font>
    </td>
  </tr>

<%
End If
Conn.Close
%>
</table>
</body>