<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

' =====================================================
' CIVIL DIVISION PAGE
' =====================================================

On Error Resume Next

Dim rs
Dim unreadCount
Dim readCount
Dim holdCount
Dim forwardCount
Dim filterStatus
Dim sqlQuery

filterStatus = Trim(Request.QueryString("status"))

If filterStatus = "" Then
    filterStatus = "UNREAD"
End If

' ================= COUNTS =================

unreadCount = conn.Execute( _
"SELECT COUNT(*) AS total FROM outward_tapal " & _
"WHERE current_division='CIVIL' " & _
"AND accepted_status='PENDING' " & _
"AND status_flag <> 'D'")("total")

readCount = conn.Execute( _
"SELECT COUNT(*) AS total FROM outward_tapal " & _
"WHERE current_division='CIVIL' " & _
"AND accepted_status='READ' " & _
"AND tapal_status <> 'HOLD' " & _
"AND tapal_status <> 'FORWARDED' " & _
"AND status_flag <> 'D'")("total")

holdCount = conn.Execute( _
"SELECT COUNT(*) AS total FROM outward_tapal " & _
"WHERE current_division='CIVIL' " & _
"AND tapal_status='HOLD' " & _
"AND status_flag <> 'D'")("total")

forwardCount = conn.Execute( _
"SELECT COUNT(*) AS total FROM outward_tapal " & _
"WHERE previous_division='CIVIL' " & _
"AND tapal_status='FORWARDED'")("total")

' ================= FILTER LOGIC =================

sqlQuery = "SELECT * FROM outward_tapal WHERE current_division='CIVIL' AND status_flag <> 'D' "

If filterStatus = "UNREAD" Then

    sqlQuery = sqlQuery & _
    "AND accepted_status='PENDING' "

ElseIf filterStatus = "READ" Then

    sqlQuery = sqlQuery & _
    "AND accepted_status='READ' " & _
    "AND tapal_status <> 'HOLD' " & _
    "AND tapal_status <> 'FORWARDED' "

ElseIf filterStatus = "HOLD" Then

    sqlQuery = sqlQuery & _
    "AND tapal_status='HOLD' "

ElseIf filterStatus = "FORWARDED" Then

    sqlQuery = sqlQuery & _
    "AND tapal_status='FORWARDED' "

End If

sqlQuery = sqlQuery & "ORDER BY sent_date DESC"

Set rs = conn.Execute(sqlQuery)

%>

<!DOCTYPE html>
<html>

<head>

<meta charset="UTF-8">

<title>CIVIL Division</title>


<!--#include file="../includes/header_footer.asp"-->
<div class="division-title">

CIVIL DIVISION

</div>
<link rel="stylesheet"
href="../assets/bootstrap-5.3.8-dist/css/bootstrap.min.css">

<style>
/* ================= DIVISION TITLE ================= */

.division-title{
width:100%;
background:rgb(200, 200, 201);
padding:18px;
text-align:center;
font-size:30px;
font-weight:800;
letter-spacing:1px;
color:#752c01;
box-shadow:0 3px 10px rgba(0,0,0,0.08);
border-bottom:3px solid #852b01;
}
*{
margin:0;
padding:0;
box-sizing:border-box;
}

body{
font-family:'Segoe UI',sans-serif;
background:#eef3f9;
color:#1e293b;
}



/* ================= MAIN ================= */

.main{
padding:30px;
}

/* ================= CARDS ================= */

.cards{
display:grid;
grid-template-columns:repeat(4,1fr);
gap:24px;
margin-bottom:30px;
}

.card-link{
text-decoration:none;
}

.card{
background:white;
padding:26px;
border-radius:24px;
display:flex;
align-items:center;
gap:20px;
box-shadow:0 8px 22px rgba(15,23,42,0.08);
transition:all 0.3s ease;
cursor:pointer;
position:relative;
overflow:hidden;
}

.card::before{
content:'';
position:absolute;
top:0;
left:0;
width:100%;
height:5px;
background:linear-gradient(to right,#ff7e15,#5b9dff);
}

.card:hover{
transform:translateY(-6px);
box-shadow:0 14px 28px rgba(0,0,0,0.12);
}

.active-card{
background:#eff6ff;
border-bottom:3px solid #852b01;
}

.icon-box{
width:70px;
height:70px;
border-radius:18px;
display:flex;
align-items:center;
justify-content:center;
box-shadow:0 5px 12px rgba(0,0,0,0.12);
flex-shrink:0;
}

.card h3{
font-size:15px;
color:#64748b;
margin-bottom:6px;
font-weight:600;
}

.card h1{
font-size:42px;
font-weight:800;
}
.blue{
background:linear-gradient(135deg,#1565ff,#5b9dff);
}

.green{
background:linear-gradient(135deg,#0f9d58,#57d98c);
}

.orange{
background:linear-gradient(135deg,#ff9800,#ffc046);
}

.red{
background:linear-gradient(135deg,#ff3d57,#ff7b8f);
}

/* ================= TABLE ================= */

.table-box{
background:white;
border-radius:26px;
overflow:hidden;
box-shadow:0 8px 25px rgba(15,23,42,0.08);
}

.table-header{
padding:24px 28px;
display:flex;
justify-content:space-between;
align-items:center;
border-bottom:1px solid #edf2f7;
background:linear-gradient(to right,#f5f9ff,#ffffff);
}

.table-header h2{
font-size:25px;
font-weight:800;
color:#0f172a;
display:flex;
align-items:center;
gap:10px;
}

.search-box{
padding:22px 28px;
background:#fafcff;
border-bottom:1px solid #edf2f7;
}

.search-box input{
width:360px;
padding:14px 18px;
border:1px solid #dbe2ea;
border-radius:14px;
font-size:15px;
outline:none;
background:white;
transition:0.3s;
box-shadow:0 3px 10px rgba(0,0,0,0.03);
}

.search-box input:focus{
border-color:#852b01;
box-shadow:0 0 0 4px rgba(21,101,255,0.12);
}

table{
width:100%;
border-collapse:collapse;
}

table th{
background:#f8fafc;
padding:18px;
text-align:left;
font-size:14px;
font-weight:700;
color:#475569;
border-bottom:1px solid #e2e8f0;
}

table td{
padding:18px;
border-bottom:1px solid #f1f5f9;
font-size:14px;
vertical-align:top;
color:#1e293b;
}

table tr{
transition:0.2s;
}

table tr:hover{
background:#f8fbff;
}

/* ================= STATUS ================= */

.status{
padding:8px 16px;
border-radius:30px;
font-size:12px;
font-weight:700;
display:inline-block;
}

.unread{
background:#dbeafe;
color:#1565ff;
}

.read{
background:#dcfce7;
color:#16a34a;
}

.hold{
background:#fff4d6;
color:#ff9800;
}

.forwarded{
background:#efe7ff;
color:#7c3aed;
}

/* ================= ACTION ================= */

.action-box{
display:flex;
flex-wrap:wrap;
gap:10px;
min-width:330px;
}
.action-box form{
margin:0;
}

/* FIRST ROW */

.action-box form:nth-child(1),
.action-box form:nth-child(2),
.action-box form:nth-child(3){
display:inline-block;
}

/* SECOND ROW */

.action-box form:nth-child(4){
width:100%;
display:flex;
gap:10px;
margin-top:2px;
}

.action-box form:nth-child(4) select{
flex:1;
}

.action-box form:nth-child(4) button{
min-width:110px;
}

.action-box button{
padding:10px 14px;
font-size:12px;
height:40px;
width:auto;
min-width:95px;
border:none;
border-radius:14px;
font-weight:700;
cursor:pointer;
color:white;
transition:all 0.25s ease;
display:flex;
align-items:center;
justify-content:center;
gap:8px;
box-shadow:0 5px 12px rgba(0,0,0,0.08);
}

.action-box button:hover{
transform:translateY(-2px);
filter:brightness(1.05);
}

.action-box button:disabled{
opacity:0.45;
cursor:not-allowed;
transform:none;
}

.read-btn{
background:linear-gradient(135deg,#0f9d58,#57d98c);
}

.hold-btn{
background:linear-gradient(135deg,#ff9800,#ffc046);
}

.edit-btn{
background:linear-gradient(135deg,#475569,#94a3b8);
}

.forward-btn{
background:linear-gradient(135deg,#1565ff,#5b9dff);
}

.action-box select{
padding:11px 14px;
border-radius:14px;
border:1px solid #dbe2ea;
font-size:14px;
outline:none;
background:white;
transition:0.3s;
height:44px;

width:160px;
min-width:160px;
max-width:160px;
}

.action-box select:focus{
border-color:#852b01;
box-shadow:0 0 0 4px rgba(21,101,255,0.12);
}

@media(max-width:1200px){

.cards{
grid-template-columns:repeat(2,1fr);
}

}

@media(max-width:768px){

.cards{
grid-template-columns:1fr;
}


.search-box input{
width:100%;
}

.table-box{
overflow-x:auto;
}

}
.icon-box{
width:70px;
height:70px;
border-radius:18px;
display:flex;
align-items:center;
justify-content:center;
box-shadow:0 5px 12px rgba(0,0,0,0.12);
flex-shrink:0;
}

.icon-box svg{
width:32px;
height:32px;
fill:white;
}

</style>

</head>

<body>



<!-- ================= MAIN ================= -->

<div class="main">

<!-- ================= CARDS ================= -->

<div class="cards">

<!-- ================= UNREAD ================= -->

<a href="civil.asp?status=UNREAD" class="card-link">

<div class="card <% If filterStatus="UNREAD" Then Response.Write("active-card") End If %>">

<div class="icon-box blue">

<svg xmlns="http://www.w3.org/2000/svg"
viewBox="0 0 16 16"
width="32"
height="32"
fill="white">

<path d="M0 4a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v8a2 
2 0 0 1-2 2H2a2 2 0 0 1-2-2V4zm2-.5a.5.5 0 0 
0-.5.5v.217l6.5 3.9 6.5-3.9V4a.5.5 0 0 
0-.5-.5H2z"/>

</svg>

</div>

<div>
<h3>Unread</h3>
<h1 style="color:#1565ff"><%=unreadCount%></h1>
</div>

</div>

</a>

<!-- ================= READ ================= -->

<a href="civil.asp?status=READ" class="card-link">

<div class="card <% If filterStatus="READ" Then Response.Write("active-card") End If %>">

<div class="icon-box green">

<svg xmlns="http://www.w3.org/2000/svg"
viewBox="0 0 16 16"
width="32"
height="32"
fill="white">

<path d="M16 8s-3-5.5-8-5.5S0 8 0 
8s3 5.5 8 5.5S16 8 16 8zM8 
12a4 4 0 1 1 0-8 4 4 0 0 1 0 
8zm0-1.5A2.5 2.5 0 1 0 8 
5.5a2.5 2.5 0 0 0 0 5z"/>

</svg>

</div>

<div>
<h3>Read</h3>
<h1 style="color:#16a34a"><%=readCount%></h1>
</div>

</div>

</a>

<!-- ================= HOLD ================= -->

<a href="civil.asp?status=HOLD" class="card-link">

<div class="card <% If filterStatus="HOLD" Then Response.Write("active-card") End If %>">

<div class="icon-box orange">

<svg xmlns="http://www.w3.org/2000/svg"
viewBox="0 0 16 16">

<path d="M5 3h2v10H5zm4 0h2v10H9z"/>

</svg>

</div>

<div>
<h3>Hold</h3>
<h1 style="color:#ff9800"><%=holdCount%></h1>
</div>

</div>

</a>

<!-- ================= FORWARDED ================= -->

<a href="civil.asp?status=FORWARDED" class="card-link">

<div class="card <% If filterStatus="FORWARDED" Then Response.Write("active-card") End If %>">

<div class="icon-box red">

<svg xmlns="http://www.w3.org/2000/svg"
viewBox="0 0 16 16">

<path d="M15 8 1 1v5l10 2-10 2v5z"/>

</svg>

</div>

<div>
<h3>Forwarded</h3>
<h1 style="color:#ff3d57"><%=forwardCount%></h1>
</div>

</div>

</a>

</div>

<!-- ================= TABLE BOX ================= -->

<div class="table-box">

<div class="table-header">

<h2>

<!-- TABLE HEADER ICON -->

<svg xmlns="http://www.w3.org/2000/svg"
width="28"
height="28"
fill="#1565ff"
viewBox="0 0 16 16">

<path d="M4.98 1a2 2 0 0 0-1.94 1.515L.165 
11.233A2 2 0 0 0 2.104 14h11.792a2 2 0 0 0 
1.94-2.767L12.96 2.515A2 2 0 0 0 11.02 1H4.98z"/>

</svg>

<%

If filterStatus = "UNREAD" Then

    Response.Write("Unread Tapals")

ElseIf filterStatus = "READ" Then

    Response.Write("Read Tapals")

ElseIf filterStatus = "HOLD" Then

    Response.Write("Hold Tapals")

ElseIf filterStatus = "FORWARDED" Then

    Response.Write("Forwarded Tapals")

End If

%>

</h2>

</div>

<!-- ================= SEARCH ================= -->

<div class="search-box">

<input type="text"
id="searchInput"
placeholder="Search Tapal..."
onkeyup="searchTable()">

</div>

<!-- ================= TABLE ================= -->

<table id="tapalTable">

<tr>

<th>Tapal No</th>
<th>Date</th>
<th>Sender Name</th>
<th>From Division</th>
<th>Subject</th>
<th>Address</th>
<th>Stamp Value</th>
<th>Tapal Type</th>
<th>EMS Postal No</th>
<th>Zone No</th>
<th>Status</th>
<th>Action</th>

</tr>

<%

Do Until rs.EOF

Dim statusText
Dim statusClass

If rs("tapal_status") = "HOLD" Then

    statusText = "HOLD"
    statusClass = "hold"

ElseIf rs("accepted_status") = "PENDING" Then

    statusText = "UNREAD"
    statusClass = "unread"

ElseIf rs("tapal_status") = "FORWARDED" Then

    statusText = "FORWARDED"
    statusClass = "forwarded"

Else

    statusText = "READ"
    statusClass = "read"

End If

%>

<tr>

<td><b><%=rs("tapal_no")%></b></td>

<td>
<%=Day(rs("sent_date")) & "-" & Month(rs("sent_date")) & "-" & Year(rs("sent_date"))%>
</td>

<td><%=rs("sent_by")%></td>

<td><%=rs("previous_division")%></td>

<td><%=rs("subject")%></td>

<td><%=rs("address")%></td>

<td><%=rs("stamp_value")%></td>

<td><%=rs("tapal_type")%></td>

<td><%=rs("ems_postal_no")%></td>

<td><%=rs("zone_no")%></td>

<td>

<span class="status <%=statusClass%>">

<%=statusText%>

</span>

</td>

<td>

<%

Dim isUnread
Dim isRead
Dim isHold
Dim isForwarded

isUnread    = False
isRead      = False
isHold      = False
isForwarded = False

If rs("accepted_status") = "PENDING" Then
    isUnread = True
End If

If rs("accepted_status") = "READ" Then
    isRead = True
End If

If rs("tapal_status") = "HOLD" Then
    isHold = True
End If

If rs("tapal_status") = "FORWARDED" Then
    isForwarded = True
End If

%>

<div class="action-box">

<!-- ================= READ ================= -->

<form method="post"
action="forward_tapal.asp">

<input type="hidden"
name="tapal_no"
value="<%=rs("tapal_no")%>">

<input type="hidden"
name="action_type"
value="READ">

<button type="submit"
class="read-btn"

<%

If isRead OR isHold OR isForwarded Then
    Response.Write("disabled")
End If

%>>

<!-- READ ICON -->

<svg xmlns="http://www.w3.org/2000/svg"
width="18"
height="18"
fill="white"
viewBox="0 0 16 16">

<path d="M2 2h12v12H2z"/>

</svg>

Read

</button>

</form>

<!-- ================= HOLD ================= -->

<form method="post"
action="forward_tapal.asp">

<input type="hidden"
name="tapal_no"
value="<%=rs("tapal_no")%>">

<input type="hidden"
name="action_type"
value="HOLD">

<button type="submit"
class="hold-btn"

<%

If isUnread OR isHold OR isForwarded Then
    Response.Write("disabled")
End If

%>>

<!-- HOLD ICON -->

<svg xmlns="http://www.w3.org/2000/svg"
width="18"
height="18"
fill="white"
viewBox="0 0 16 16">

<path d="M5 3h2v10H5zm4 0h2v10H9z"/>

</svg>

Hold

</button>

</form>

<!-- ================= EDIT ================= -->

<form method="post"
action="forward_tapal.asp">

<input type="hidden"
name="tapal_no"
value="<%=rs("tapal_no")%>">

<input type="hidden"
name="action_type"
value="EDIT">

<button type="submit"
class="edit-btn"

<%

If Not isHold Then
    Response.Write("disabled")
End If

%>>

<!-- EDIT ICON -->

<svg xmlns="http://www.w3.org/2000/svg"
width="18"
height="18"
fill="white"
viewBox="0 0 16 16">

<path d="M12.146.146a.5.5 0 0 1 .708 0l3 
3a.5.5 0 0 1 0 .708L5.207 14.5H2v-3.207z"/>

</svg>

Edit

</button>

</form>

<!-- ================= FORWARD ================= -->

<form method="post"
action="forward_tapal.asp">

<input type="hidden"
name="tapal_no"
value="<%=rs("tapal_no")%>">

<input type="hidden"
name="action_type"
value="FORWARD">

<select name="forward_division"

<%

If isUnread OR isHold OR isForwarded Then
    Response.Write("disabled")
End If

%>

required>

<option value="">Forward To</option>

<option>CS</option>
<option>ES-I</option>
<option>ES-II</option>
<option>ES-III</option>
<option>ETM</option>
<option>FINANCE</option>
<option>HORTICULTURE</option>
<option>HR</option>
<option>ROADS</option>
<option>WSD</option>
<option>OTHERS</option>

</select>

<button type="submit"
class="forward-btn"

<%

If isUnread OR isHold OR isForwarded Then
    Response.Write("disabled")
End If

%>>

<!-- FORWARD ICON -->

<svg xmlns="http://www.w3.org/2000/svg"
width="18"
height="18"
fill="white"
viewBox="0 0 16 16">

<path d="M15 8 1 1v5l10 2-10 2v5z"/>

</svg>

Forward

</button>

</form>

</div>

</td>

</tr>

<%

rs.MoveNext
Loop

%>

</table>

</div>

</div>

<script>

function searchTable() {

    let input = document
        .getElementById("searchInput")
        .value
        .toLowerCase()
        .trim();

    let table = document.getElementById("tapalTable");

    let tr = table.getElementsByTagName("tr");

    for (let i = 1; i < tr.length; i++) {

        let rowText = tr[i]
            .innerText
            .toLowerCase()
            .replace(/\s+/g, ' ');

        if (rowText.includes(input)) {

            tr[i].style.display = "";

        } else {

            tr[i].style.display = "none";

        }

    }

}

</script>
<!--#include file="../includes/footer.asp"-->
</body>
</html>