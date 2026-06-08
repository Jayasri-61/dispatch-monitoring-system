<%
Dim conn, connStr

Set conn = Server.CreateObject("ADODB.Connection")

connStr = "Provider=SQLOLEDB;Data Source=.\SQLEXPRESS;Initial Catalog=testdb;Integrated Security=SSPI;"

conn.Open connStr
%>