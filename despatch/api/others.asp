
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

' ================= ES-I DIVISION DATA =================

Dim rs
Dim incomingCount
Dim forwardedCount

Set rs = conn.Execute("SELECT * FROM outward_tapal WHERE current_division='OTHERS' AND status_flag <> 'D' ORDER BY sent_date DESC")

incomingCount = conn.Execute("SELECT COUNT(*) AS total FROM outward_tapal WHERE current_division='OTHERS' AND status_flag <> 'D'")("total")

forwardedCount = conn.Execute("SELECT COUNT(*) AS total FROM outward_tapal WHERE previous_division='OTHERS'")("total")
%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<title>OTHERS</title>

<link rel="stylesheet"
href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">

<style>

body{
background:#f5f7fb;
font-family:'Segoe UI',sans-serif;
margin:0;
}

/* ================= HEADER ================= */

.top-header{
background:white;
padding:18px 30px;
display:flex;
justify-content:space-between;
align-items:center;
border-bottom:2px solid #ff6b00;
}

.logo-section{
display:flex;
align-items:center;
gap:15px;
}

.logo-section img{
width:55px;
}

.logo-text h2{
margin:0;
font-size:18px;
color:#ff6b00;
font-weight:800;
}

.logo-text p{
margin:0;
font-size:13px;
color:#555;
}

.page-title{
font-size:26px;
font-weight:800;
color:#003399;
}

.user-box{
display:flex;
align-items:center;
gap:12px;
}

.user-box i{
font-size:38px;
color:#ff7a00;
}

.user-box h4{
margin:0;
font-size:16px;
}

.user-box p{
margin:0;
font-size:13px;
color:#666;
}

/* ================= CONTENT ================= */

.content{
padding:30px;
}

/* ================= CARDS ================= */

.cards{
display:grid;
grid-template-columns:1fr 1fr;
gap:25px;
margin-bottom:30px;
}

.card{
background:white;
padding:28px;
border-radius:16px;
display:flex;
align-items:center;
gap:20px;
box-shadow:0 4px 10px rgba(0,0,0,0.06);
}

.card i{
width:80px;
height:80px;
border-radius:50%;
display:flex;
align-items:center;
justify-content:center;
font-size:38px;
}

.card-blue i{
background:#e8f1ff;
color:#1565ff;
}

.card-green i{
background:#eaf9ea;
color:#28a745;
}

.card h2{
margin:0;
font-size:22px;
}

.card-count{
font-size:52px;
font-weight:800;
margin-top:5px;
}

.blue{
color:#1565ff;
}

.green{
color:#28a745;
}

/* ================= TABLE SECTION ================= */

.table-section{
background:white;
border-radius:18px;
box-shadow:0 4px 10px rgba(0,0,0,0.06);
overflow:hidden;
}

.table-header{
padding:22px 25px;
display:flex;
justify-content:space-between;
align-items:center;
border-bottom:1px solid #eee;
}

.table-header h2{
margin:0;
font-size:20px;
display:flex;
align-items:center;
gap:12px;
}

.table-header h2 i{
color:#ff6b00;
}

.refresh-btn{
padding:12px 20px;
border:2px solid #1565ff;
background:white;
border-radius:10px;
color:#1565ff;
font-weight:700;
cursor:pointer;
}

.search-box{
padding:20px 25px;
}

.search-box input{
width:350px;
padding:14px;
border-radius:10px;
border:1px solid #ddd;
font-size:15px;
}

/* ================= TABLE ================= */

table{
width:100%;
border-collapse:collapse;
}

table th{
background:#f7f9fc;
padding:16px;
text-align:left;
font-size:15px;
}

table td{
padding:16px;
border-bottom:1px solid #eee;
font-size:15px;
}

.status-new{
background:#e8f1ff;
color:#1565ff;
padding:7px 14px;
border-radius:20px;
font-weight:700;
font-size:13px;
}

.status-read{
background:#fff4d9;
color:#d98b00;
padding:7px 14px;
border-radius:20px;
font-weight:700;
font-size:13px;
}

/* ================= ACTION ================= */

.action-box{
display:flex;
gap:10px;
align-items:center;
}

.action-box select{
padding:10px;
border-radius:8px;
border:1px solid #ccc;
}

.forward-btn{
background:#1565ff;
color:white;
border:none;
padding:11px 18px;
border-radius:8px;
cursor:pointer;
font-weight:700;
}

/* ================= INFO ================= */

.info-box{
margin-top:25px;
background:#f4f8ff;
border:1px solid #cfe1ff;
padding:25px;
border-radius:14px;
}

.info-box h3{
margin-top:0;
color:#1565ff;
}

.info-box p{
margin-bottom:0;
line-height:1.8;
}

</style>

</head>

<body>

<div class="top-header">

<div class="logo-section">

<img src="assets/images/nlc-logo.png">

<div class="logo-text">
<h2>NLCIL DESPATCH</h2>
<p>TAPAL TRACKING SYSTEM</p>
</div>

</div>

<div class="page-title">
ES-I DIVISION
</div>

<div class="user-box">

<i class="fa-solid fa-circle-user"></i>

<div>
<h4>ES-I Division User</h4>
<p>ES-I DIVISION</p>
</div>

</div>

</div>

<div class="content">

<div class="cards">

<div class="card card-blue">

<i class="fa-regular fa-envelope"></i>

<div>
<h2>Incoming Tapal Count</h2>
<div class="card-count blue"><%=incomingCount%></div>
<p>Tapals received in ES-I Division</p>
</div>

</div>

<div class="card card-green">

<i class="fa-regular fa-paper-plane"></i>

<div>
<h2>Forwarded Tapal Count</h2>
<div class="card-count green"><%=forwardedCount%></div>
<p>Tapals forwarded from ES-I Division</p>
</div>

</div>

</div>

<div class="table-section">

<div class="table-header">

<h2>
<i class="fa-solid fa-inbox"></i>
Incoming Tapals - ES-I Division
</h2>

<button class="refresh-btn"
onclick="window.location.href='es1.asp'">

<i class="fa-solid fa-rotate"></i>
Refresh

</button>

</div>

<div class="search-box">

<input type="text"
id="searchInput"
placeholder="Search by Tapal No, Subject, Sender..."
onkeyup="searchTable()">

</div>

<table id="tapalTable">

<tr>
<th>Sl No</th>
<th>Tapal No</th>
<th>Received Date</th>
<th>From (Division)</th>
<th>Subject</th>
<th>Tapal Type</th>
<th>Status</th>
<th>Action</th>
</tr>

<%

Dim count
count = 1

Do Until rs.EOF

%>

<tr>

<td><%=count%></td>

<td><%=rs("tapal_no")%></td>

<td>
<%=Day(rs("sent_date")) & "-" & Right("0" & Month(rs("sent_date")),2) & "-" & Year(rs("sent_date"))%>
</td>

<td><%=rs("previous_division")%></td>

<td><%=rs("subject")%></td>

<td><%=rs("tapal_type")%></td>

<td>

<%

If rs("tapal_status") = "New" Then

%>

<span class="status-new">New</span>

<%

Else

%>

<span class="status-read">Read</span>

<%

End If

%>

</td>

<td>

<form method="post" action="forward_tapal.asp">

<div class="action-box">

<input type="hidden"
name="tapal_no"
value="<%=rs("tapal_no")%>">

<select name="forward_division" required>

<option value="">-- Forward To --</option>

<option>CIVIL</option>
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

<button type="submit" class="forward-btn">

<i class="fa-solid fa-paper-plane"></i>
Forward

</button>

</div>

</form>

</td>

</tr>

<%

count = count + 1

rs.MoveNext
Loop

%>

</table>

</div>

<div class="info-box">

<h3>
<i class="fa-solid fa-circle-info"></i>
How Forwarding Works
</h3>

<p>
Select the division to which you want to forward this tapal and click the Forward button.
<br>
The tapal will be moved to the selected division's inbox.
</p>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

<script>

function searchTable() {

let input = document.getElementById("searchInput").value.toLowerCase();

let table = document.getElementById("tapalTable");

let tr = table.getElementsByTagName("tr");

for (let i = 1; i < tr.length; i++) {

let rowText = tr[i].innerText.toLowerCase();

if (rowText.indexOf(input) > -1) {
    tr[i].style.display = "";
} else {
    tr[i].style.display = "none";
}

}

}

</script>

</body>
</html>