
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%  
Dim selectedDept
selectedDept = Trim(Request.QueryString("dept"))

' ================= TOTAL USERS =================

Dim totalUsers
Dim rsTotal

Set rsTotal = conn.Execute("SELECT COUNT(*) AS total FROM users")

If Not rsTotal.EOF Then
    totalUsers = rsTotal("total")
Else
    totalUsers = 0
End If

' ================= DEPARTMENTS =================

Dim departments
departments = Array( _
"ADMIN", _
"CIVIL", _
"CS", _
"ES-I", _
"ES-II", _
"ES-III", _
"ETM", _
"FINANCE", _
"HORTICULTURE", _
"HR", _
"ROADS", _
"WSD" _
)

' ================= FILTER QUERY =================

Dim sql

If selectedDept = "" OR UCase(selectedDept) = "ALL" Then
    sql = "SELECT * FROM users ORDER BY created_at DESC"
Else
    sql = "SELECT * FROM users WHERE UPPER(department)='" & Replace(UCase(selectedDept),"'","''") & "' ORDER BY created_at DESC"
End If

Dim rsUsers
Set rsUsers = conn.Execute(sql)

' ================= ICON FUNCTION =================
Function GetDeptIcon(dept)

    Select Case UCase(dept)

        Case "ADMIN"
            GetDeptIcon = "🛡️"

        Case "CIVIL"
            GetDeptIcon = "🏢"

        Case "CS"
            GetDeptIcon = "💻"

        Case "ES-I"
            GetDeptIcon = "⚡"

        Case "ES-II"
            GetDeptIcon = "🔋"

        Case "ES-III"
            GetDeptIcon = "🔌"

        Case "ETM"
            GetDeptIcon = "🖥️"

        Case "FINANCE"
            GetDeptIcon = "💰"

        Case "HORTICULTURE"
            GetDeptIcon = "🌿"

        Case "HR"
            GetDeptIcon = "👨‍💼"

        Case "ROADS"
            GetDeptIcon = "🛣️"

        Case "WSD"
            GetDeptIcon = "💧"

        Case Else
            GetDeptIcon = "📁"

    End Select

End Function
%>

<!DOCTYPE html>
<html lang="en">

<head>
<meta charset="UTF-8">
<title>Users Management</title>

<!--#include file="../includes/header.asp"-->

<style>

body{
margin:0;
font-family:'Poppins',sans-serif;
background:linear-gradient(135deg,#eef2ff,#f8fafc);
}

/* ================= LAYOUT ================= */

.content{
padding:30px;
}

/* ================= HEADER ================= */

.page-title{
display:flex;
align-items:center;
gap:15px;
margin-bottom:25px;
}

.page-title span{
font-size:36px;
}

.page-title h2{
font-size:34px;
font-weight:800;
color:#ff5e00;
}

/* ================= TOTAL CARD ================= */

.top-card{
display:flex;
align-items:center;
gap:20px;
padding:25px;
background:linear-gradient(135deg,#adc3e7,#757474);
color:rgb(2, 2, 83);
border-radius:20px;
box-shadow:0 10px 25px rgba(0,0,0,0.15);
margin-bottom:25px;
}

.top-icon{
width:70px;
height:70px;
border-radius:50%;
background:rgba(255,255,255,0.2);
display:flex;
align-items:center;
justify-content:center;
font-size:30px;
}

.top-card h1{
font-size:48px;
margin:0;
}

.top-card p{
margin:0;
opacity:0.9;
}

/* ================= DEPARTMENTS ================= */

.section-title{
font-size:24px;
font-weight:700;
margin:20px 0;
color:#111f3f;
}

.dept-grid{
display:grid;
grid-template-columns:repeat(auto-fit,minmax(180px,1fr));
gap:18px;
}

.dept-card{
text-decoration:none;
background:white;
padding:15px;
border-radius:30px;
box-shadow:0 8px 20px rgba(0,0,0,0.08);
transition:0.3s;
border:2px solid transparent;
position:relative;
overflow:hidden;
}

.dept-card:hover{
transform:translateY(-6px);
box-shadow:0 12px 25px rgba(0,0,0,0.12);
border-color:#2563eb;
}

.dept-card.active{
background:linear-gradient(135deg,#e0f2fe,#ffffff);
border-color:#2563eb;
}

.dept-icon{
font-size:28px;
margin-bottom:10px;
}

.dept-name{
font-size:16px;
font-weight:700;
color:#111827;
}

.dept-count{
font-size:30px;
font-weight:700;
color:#e26403;
margin-top:10px;
}

/* ================= TABLE ================= */

.table-box{
margin-top:30px;
background:white;
border-radius:18px;
overflow:hidden;
box-shadow:0 10px 25px rgba(0,0,0,0.08);
}

table{
width:100%;
border-collapse:collapse;
min-width:900px;
}

th{
background:#212d49;
color:white;
padding:16px;
text-align:left;
font-size:14px;
}

td{
padding:16px;
border-bottom:1px solid #eee;
font-size:14px;
color:#374151;
}

tr:hover{
background:#f9fafb;
}

/* ================= USER ================= */

.user-info{
display:flex;
align-items:center;
gap:10px;
}

.user-avatar{
width:40px;
height:40px;
border-radius:50%;
background:linear-gradient(135deg,#94949b,#d1cbcb);
display:flex;
align-items:center;
justify-content:center;
color:white;
}

/* ================= BADGES ================= */

.dept-badge{
padding:6px 12px;
border-radius:20px;
background:#e0f2fe;
color:#0284c7;
font-size:12px;
font-weight:600;
}

.status{
padding:6px 12px;
border-radius:20px;
background:#dcfce7;
color:#16a34a;
font-size:12px;
font-weight:600;
}

.empty{
text-align:center;
padding:30px;
color:#6b7280;
}

/* ================= DARK MODE ================= */

body.dark-mode{
background:#0f172a;
color:white;
}

body.dark-mode .dept-card,
body.dark-mode .table-box{
background:#1e293b;
}

body.dark-mode th{
background:#0f172a;
}

body.dark-mode td,
body.dark-mode h2,
body.dark-mode h3,
body.dark-mode div{
color:white;
}

</style>
</head>

<body>

<div class="content">

<!-- TITLE -->
<div class="page-title">
<span>👥</span>
<h2>Users Management</h2>
</div>

<!-- TOTAL USERS -->
<div class="top-card">

<div class="top-icon">
<span>👨‍💼</span>
</div>

<div>
<h1><%=totalUsers%></h1>
<p>Total Registered Users</p>
</div>

</div>

<!-- DEPARTMENTS -->
<div class="section-title">Department Wise Users</div>

<div class="dept-grid">

<!-- ALL -->
<a href="users.asp" class="dept-card <% If selectedDept="" Then Response.Write("active") End If %>">

<div class="dept-icon">📚</div>

<div class="dept-name">ALL</div>

<div class="dept-count"><%=totalUsers%></div>

</a>

<%

Dim i, deptName, rsDept, deptCount

For i = 0 To UBound(departments)

deptName = departments(i)

Set rsDept = conn.Execute("SELECT COUNT(*) AS total FROM users WHERE UPPER(department)='" & deptName & "'")

deptCount = rsDept("total")

%>

<a href="users.asp?dept=<%=Server.URLEncode(deptName)%>"
class="dept-card <% If UCase(selectedDept)=UCase(deptName) Then Response.Write("active") End If %>">

<div class="dept-icon">
<%=GetDeptIcon(deptName)%>
</div>

<div class="dept-name"><%=deptName%></div>

<div class="dept-count"><%=deptCount%></div>

</a>

<%
Next
%>

</div>

<!-- TABLE -->
<div class="table-box">

<table>

<tr>
<th>SI.NO</th>
<th>User</th>
<th>Employee ID</th>
<th>Department</th>
<th>Created Date</th>
<th>Status</th>
</tr>

<%

Dim siNo
siNo = 1

If Not rsUsers.EOF Then

Do Until rsUsers.EOF
%>

<tr>
<td><%=siNo%></td>

<td>
<div class="user-info">

<div class="user-avatar">
<span style="font-size:20px;">👤</span>
</div>

<div><%=rsUsers("username")%></div>

</div>
</td>

<td><%=rsUsers("employee_id")%></td>

<td><span class="dept-badge"><%=rsUsers("department")%></span></td>

<td>
<%=Day(rsUsers("created_at")) & "-" & Right("0" & Month(rsUsers("created_at")),2) & "-" & Year(rsUsers("created_at")) & " " & TimeValue(rsUsers("created_at"))%>
</td>

<td><span class="status">Active</span></td>

</tr>

<%
siNo = siNo + 1
rsUsers.MoveNext
Loop

Else
%>

<tr>
<td colspan="6" class="empty">No users found</td>
</tr>

<%
End If
%>

</table>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>

