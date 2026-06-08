```asp
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Dim filterType
Dim selectedTapal
Dim sql
Dim rsTapals
Dim rsDetails

filterType    = Trim(Request.QueryString("filter"))
selectedTapal = Trim(Request.QueryString("tapal_no"))

If filterType = "" Then
    filterType = "all"
End If

' =========================================================
' TOTAL COUNT
' =========================================================

Dim totalCount
Dim rsCount

Set rsCount = conn.Execute( _
"SELECT COUNT(*) AS total FROM outward_tapal " & _
"WHERE UPPER(division)='HR' AND (status_flag IS NULL OR status_flag <> 'D')")

totalCount = rsCount("total")

' =========================================================
' FILTER QUERY
' =========================================================

sql = "SELECT * FROM outward_tapal WHERE UPPER(division)='HR' "

sql = sql & " AND (status_flag IS NULL OR status_flag <> 'D') "

If filterType = "unread" Then
    sql = sql & " AND (LOWER(tap_mode)='active' OR tap_mode IS NULL) "
End If

If filterType = "seen" Then
    sql = sql & " AND sent_by IS NOT NULL "
End If

If filterType = "forwarded" Then
    sql = sql & " AND sent_by IS NOT NULL "
End If

sql = sql & " ORDER BY sent_date DESC"

Set rsTapals = conn.Execute(sql)

' =========================================================
' DEFAULT FIRST TAPAL
' =========================================================

If selectedTapal = "" Then

    Dim rsFirst

    Set rsFirst = conn.Execute(sql)

    If Not rsFirst.EOF Then
        selectedTapal = rsFirst("tapal_no")
    End If

End If

' =========================================================
' DETAILS QUERY
' =========================================================

If selectedTapal <> "" Then

    Set rsDetails = conn.Execute( _
    "SELECT * FROM outward_tapal WHERE tapal_no='" & _
    Replace(selectedTapal,"'","''") & "'")

End If

%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">

<title>HR Division</title>

<link rel="stylesheet"
href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">

<style>

*{
margin:0;
padding:0;
box-sizing:border-box;
font-family:'Segoe UI',sans-serif;
}

body{
background:#f5f7fb;
overflow:hidden;
}

/* =========================================================
TOPBAR
========================================================= */

.topbar{
height:90px;
background:linear-gradient(to right,#001a8d,#0028d8);
padding:0 30px;
display:flex;
align-items:center;
justify-content:space-between;
color:white;
box-shadow:0 3px 12px rgba(0,0,0,0.18);
}

.top-left{
display:flex;
align-items:center;
gap:18px;
}

.logo{
width:68px;
height:68px;
border-radius:50%;
background:white;
padding:4px;
}

.title h1{
font-size:20px;
font-weight:800;
}

.title p{
font-size:13px;
margin-top:4px;
opacity:0.95;
}

.welcome-box{
background:rgba(255,255,255,0.08);
padding:14px 20px;
border-radius:14px;
border:1px solid rgba(255,255,255,0.15);
}

.welcome-box h2{
font-size:16px;
font-weight:700;
}

.welcome-box span{
color:#ffd600;
}

.welcome-box p{
margin-top:5px;
font-size:13px;
}

.red-dot{
width:10px;
height:10px;
background:red;
border-radius:50%;
display:inline-block;
margin-left:5px;
}

.search-box{
width:420px;
position:relative;
}

.search-box input{
width:100%;
padding:14px 50px 14px 18px;
border:none;
border-radius:12px;
font-size:15px;
outline:none;
}

.search-box i{
position:absolute;
right:18px;
top:16px;
font-size:18px;
color:#666;
}

.top-right{
display:flex;
align-items:center;
gap:25px;
}

.notification{
position:relative;
font-size:24px;
cursor:pointer;
}

.notification-count{
position:absolute;
top:-10px;
right:-10px;
width:24px;
height:24px;
border-radius:50%;
background:red;
display:flex;
align-items:center;
justify-content:center;
font-size:12px;
font-weight:700;
}

.profile{
display:flex;
align-items:center;
gap:12px;
}

.profile img{
width:50px;
height:50px;
border-radius:50%;
border:3px solid rgba(255,255,255,0.25);
}

.profile h3{
font-size:16px;
font-weight:600;
}

/* =========================================================
MAIN
========================================================= */

.wrapper{
display:flex;
height:calc(100vh - 90px);
overflow:hidden;
}

/* =========================================================
LEFT PANEL
========================================================= */

.left-panel{
width:370px;
background:white;
border-right:1px solid #e5e7eb;
display:flex;
flex-direction:column;
overflow-y:auto;
}

.left-header{
padding:25px;
border-bottom:1px solid #eee;
background:white;
position:sticky;
top:0;
z-index:10;
}

.left-header h2{
font-size:28px;
color:#001b68;
margin-bottom:10px;
}

.total-box{
background:linear-gradient(to right,#ff9800,#ff5e00);
padding:14px;
border-radius:15px;
color:white;
font-weight:700;
display:flex;
justify-content:space-between;
align-items:center;
font-size:16px;
}

/* =========================================================
FILTERS
========================================================= */

.filter-row{
padding:18px;
display:flex;
gap:12px;
flex-wrap:wrap;
border-bottom:1px solid #eee;
background:white;
position:sticky;
top:118px;
z-index:9;
}

.filter-btn{
padding:10px 18px;
border-radius:12px;
text-decoration:none;
font-size:14px;
font-weight:700;
background:#f3f4f6;
color:#111827;
}

.active-filter{
background:linear-gradient(to right,#2563eb,#7c3aed);
color:white;
}

/* =========================================================
TAPAL LIST
========================================================= */

.tapal-list{
padding:15px;
}

.tapal-card{
background:white;
border:1px solid #e5e7eb;
border-radius:18px;
padding:18px;
margin-bottom:15px;
cursor:pointer;
transition:0.3s;
text-decoration:none;
display:block;
}

.tapal-card:hover{
transform:translateY(-3px);
box-shadow:0 8px 18px rgba(0,0,0,0.08);
}

.active-card{
border:2px solid #2563eb;
background:#eff6ff;
}

.tapal-top{
display:flex;
justify-content:space-between;
margin-bottom:10px;
}

.tapal-no{
font-size:16px;
font-weight:800;
color:#001b68;
}

.tapal-date{
font-size:13px;
color:#6b7280;
}

.subject{
font-size:15px;
font-weight:600;
color:#111827;
margin-bottom:10px;
line-height:1.5;
}

.receiver{
font-size:14px;
color:#6b7280;
}

.badge{
margin-top:12px;
display:inline-block;
padding:7px 14px;
border-radius:30px;
font-size:12px;
font-weight:700;
background:#dbeafe;
color:#2563eb;
}

/* =========================================================
RIGHT PANEL
========================================================= */

.right-panel{
flex:1;
padding:30px;
overflow-y:auto;
}

.details-card{
background:white;
border-radius:25px;
padding:35px;
box-shadow:0 8px 25px rgba(0,0,0,0.08);
margin-bottom:20px;
}

.details-title{
display:flex;
justify-content:space-between;
align-items:center;
margin-bottom:30px;
padding-bottom:20px;
border-bottom:1px solid #eee;
}

.details-title h1{
font-size:34px;
color:#001b68;
}

.grid{
display:grid;
grid-template-columns:1fr 1fr;
gap:25px;
}

.detail-box{
background:#f9fafb;
padding:20px;
border-radius:18px;
}

.label{
font-size:13px;
font-weight:700;
color:#6b7280;
margin-bottom:10px;
text-transform:uppercase;
}

.value{
font-size:16px;
font-weight:600;
color:#111827;
word-break:break-word;
}

.full{
grid-column:1/3;
}

.empty-box{
height:100%;
display:flex;
justify-content:center;
align-items:center;
font-size:22px;
font-weight:700;
color:#9ca3af;
}

</style>

</head>

<body>

<!-- =========================================================
TOPBAR
========================================================= -->

<div class="topbar">

<div class="top-left">

<img src="../assets/images/image3.jpeg" class="logo">

<div class="title">
<h1>NLC TOWNSHIP</h1>
<p>DESPATCH & FILE TRACKING SYSTEM</p>
</div>

<div class="welcome-box">
<h2>Welcome, <span>HR Department</span></h2>
<p>You have <%=totalCount%> tapals <span class="red-dot"></span></p>
</div>

</div>

<div class="search-box">

<input type="text" placeholder="Search Tapal No, Subject...">

<i class="fa-solid fa-magnifying-glass"></i>

</div>

<div class="top-right">

<div class="notification">

<i class="fa-regular fa-bell"></i>

<div class="notification-count">
<%=totalCount%>
</div>

</div>

<div class="profile">

<img src="https://cdn-icons-png.flaticon.com/512/3135/3135715.png">

<h3>HR User</h3>

</div>

</div>

</div>

<!-- =========================================================
MAIN
========================================================= -->

<div class="wrapper">

<!-- =========================================================
LEFT PANEL
========================================================= -->

<div class="left-panel">

<div class="left-header">

<h2>
<i class="fa-solid fa-building-user"></i>
HR Division
</h2>

<div class="total-box">

<span>My Tapals</span>

<span><%=totalCount%></span>

</div>

</div>

<!-- FILTERS -->

<div class="filter-row">

<a href="anu.asp?filter=all"
class="filter-btn <% If filterType="all" Then Response.Write("active-filter") End If %>">
All
</a>

<a href="anu.asp?filter=unread"
class="filter-btn <% If filterType="unread" Then Response.Write("active-filter") End If %>">
Unread
</a>

<a href="anu.asp?filter=seen"
class="filter-btn <% If filterType="seen" Then Response.Write("active-filter") End If %>">
Seen
</a>

<a href="anu.asp?filter=forwarded"
class="filter-btn <% If filterType="forwarded" Then Response.Write("active-filter") End If %>">
Forwarded
</a>

</div>

<!-- TAPAL LIST -->

<div class="tapal-list">

<%

If Not rsTapals.EOF Then

Do Until rsTapals.EOF

Dim activeClass
activeClass = ""

If CStr(selectedTapal) = CStr(rsTapals("tapal_no")) Then
    activeClass = "active-card"
End If

%>

<a href="anu.asp?filter=<%=filterType%>&tapal_no=<%=Server.URLEncode(rsTapals("tapal_no"))%>"
class="tapal-card <%=activeClass%>">

<div class="tapal-top">

<div class="tapal-no">
<%=rsTapals("tapal_no")%>
</div>

<div class="tapal-date">
<%=rsTapals("sent_date")%>
</div>

</div>

<div class="subject">
<%=rsTapals("subject")%>
</div>

<div class="receiver">
<i class="fa-solid fa-user"></i>
<%=rsTapals("receiver")%>
</div>

<div class="badge">
<%=rsTapals("tapal_type")%>
</div>

</a>

<%

rsTapals.MoveNext
Loop

Else

%>

<div class="empty-box">
No Tapals Found
</div>

<%
End If
%>

</div>

</div>

<!-- =========================================================
RIGHT PANEL
========================================================= -->

<div class="right-panel">

<%

If selectedTapal <> "" Then

If Not rsDetails.EOF Then

%>

<div class="details-card">

<div class="details-title">

<h1>
<%=rsDetails("tapal_no")%>
</h1>

<span class="badge">
<%=rsDetails("tapal_type")%>
</span>

</div>

<div class="grid">

<div class="detail-box">
<div class="label">Date</div>
<div class="value">
<%=rsDetails("sent_date")%>
</div>
</div>

<div class="detail-box">
<div class="label">Receiver</div>
<div class="value">
<%=rsDetails("receiver")%>
</div>
</div>

<div class="detail-box">
<div class="label">Division</div>
<div class="value">
<%=rsDetails("division")%>
</div>
</div>

<div class="detail-box">
<div class="label">Sent By</div>
<div class="value">
<%=rsDetails("sent_by")%>
</div>
</div>

<div class="detail-box">
<div class="label">Dispatch No</div>
<div class="value">
<%=rsDetails("dispatch_no")%>
</div>
</div>

<div class="detail-box">
<div class="label">EMS Postal No</div>
<div class="value">
<%=rsDetails("ems_postal_no")%>
</div>
</div>

<div class="detail-box">
<div class="label">Zone No</div>
<div class="value">
<%=rsDetails("zone_no")%>
</div>
</div>

<div class="detail-box">
<div class="label">Stamp Value</div>
<div class="value">
₹ <%=rsDetails("stamp_value")%>
</div>
</div>

<div class="detail-box full">
<div class="label">Address</div>
<div class="value">
<%=rsDetails("address")%>
</div>
</div>

<div class="detail-box full">
<div class="label">Subject</div>
<div class="value">
<%=rsDetails("subject")%>
</div>
</div>

</div>

</div>

<%

Else

%>

<div class="empty-box">
No Details Found
</div>

<%

End If

Else

%>

<div class="empty-box">
Select Any Tapal
</div>

<%

End If

%>

</div>

</div>

</body>
</html>
```
