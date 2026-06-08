```asp
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Dim username
Dim employee_id
Dim department
Dim password
Dim password_hash

username     = Trim(Request.Form("username"))
employee_id  = Trim(Request.Form("employee_id"))
department   = Trim(Request.Form("department"))
password     = Trim(Request.Form("password"))

' ================= VALIDATION =================

If username = "" OR employee_id = "" OR department = "" OR password = "" Then

Response.Write("
<script>
alert('Please fill all details');
window.location='login.asp';
</script>
")

Response.End

End If

' ================= PASSWORD ENCRYPTION =================

password_hash = password & "@NLC2026"

' ================= CHECK USER ALREADY EXISTS =================

Dim rsCheck
Dim sqlCheck

sqlCheck = "SELECT * FROM users WHERE employee_id='" & _
Replace(employee_id,"'","''") & "'"

Set rsCheck = conn.Execute(sqlCheck)

If Not rsCheck.EOF Then

Response.Write("
<script>
alert('Employee ID already exists');
window.location='login.asp';
</script>
")

Response.End

End If

' ================= INSERT USER =================

Dim sql

sql = "INSERT INTO users(" & _
"username," & _
"employee_id," & _
"password_hash," & _
"department" & _
") VALUES(" & _
"'" & Replace(username,"'","''") & "'," & _
"'" & Replace(employee_id,"'","''") & "'," & _
"'" & Replace(password_hash,"'","''") & "'," & _
"'" & Replace(department,"'","''") & "'" & _
")"

conn.Execute(sql)

' ================= SUCCESS =================

Response.Write("
<script>
alert('Signup Successful');
window.location='login.asp';
</script>
")

%>
```
