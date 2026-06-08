
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

On Error Resume Next

Dim tapalNo
Dim divisionName
Dim rsMain
Dim rsTrack
Dim rsDivision

tapalNo = Trim(Request.QueryString("tapal_no"))
divisionName = Trim(Request.QueryString("division_name"))

%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<title>Tapal Tracking</title>

<!--#include file="../includes/header.asp"-->

<!-- REMOVE THIS ONLINE LINK -->
<!--
<link rel="stylesheet"
href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">
-->

<!-- ADD THIS OFFLINE STYLE -->

<style>

/* ================= OFFLINE ICON SYSTEM ================= */

.icon{
display:inline-flex;
align-items:center;
justify-content:center;
font-style:normal;
font-weight:bold;
}

/* HEADER ICONS */

.icon-route::before{content:"🛣";}
.icon-search::before{content:"🔍";}
.icon-track::before{content:"📍";}
.icon-refresh::before{content:"🔄";}
.icon-file::before{content:"📄";}
.icon-check::before{content:"✔";}
.icon-building::before{content:"🏢";}
.icon-close::before{content:"❌";}
.icon-mail::before{content:"✉";}
.icon-read::before{content:"📖";}
.icon-hold::before{content:"⏸";}
.icon-send::before{content:"📤";}

/* SIZE */

.big-icon{
font-size:34px;
color:white;
}

.mid-icon{
font-size:24px;
}

.small-icon{
font-size:18px;
}


*{
margin:0;
padding:0;
box-sizing:border-box;
}

body{
font-family:'Segoe UI',sans-serif;
background:#f4f7fb;
}

/* ================= MAIN ================= */

.main-wrapper{
width:100%;
padding:30px;
}

/* ================= HEADER ================= */

.page-header{
background:white;
border-radius:24px;
padding:30px;
display:flex;
justify-content:space-between;
align-items:center;
box-shadow:0 8px 25px rgba(0,0,0,0.06);
margin-bottom:30px;
border-top:6px solid #0239b1;
}

.title-left{
display:flex;
align-items:center;
gap:18px;
}

.title-icon{
width:75px;
height:75px;
border-radius:20px;
background:linear-gradient(135deg,#ff6b00,#ff8533);
display:flex;
align-items:center;
justify-content:center;
font-size:34px;
color:white;
}

.title-content h1{
font-size:36px;
font-weight:800;
color:#ff5e00;
margin-bottom:8px;
}

.title-content p{
font-size:16px;
color:#666;
}

.current-box{
background:#f4f8ff;
padding:20px 28px;
border-radius:18px;
border:1px solid #d9e7ff;
text-align:center;
}

.current-box h3{
font-size:14px;
color:#666;
margin-bottom:10px;
}

.current-box p{
font-size:24px;
font-weight:800;
color:#1565ff;
}

/* ================= SEARCH ================= */

.search-card{
background:white;
padding:30px;
border-radius:24px;
box-shadow:0 8px 25px rgba(0,0,0,0.06);
margin-bottom:30px;
}

.search-title{
display:flex;
align-items:center;
gap:12px;
font-size:28px;
font-weight:800;
color:#002b7f;
margin-bottom:25px;
}

.search-title i{
color:#ff6b00;
}

.search-form{
display:flex;
gap:18px;
flex-wrap:wrap;
}

.search-form input,
.search-form select{
flex:1;
height:60px;
border:2px solid #dbe4ff;
border-radius:18px;
padding:0 20px;
font-size:16px;
background:#f8fbff;
outline:none;
min-width:250px;
}

.search-form input:focus,
.search-form select:focus{
border-color:#1565ff;
background:white;
}

.search-btn,
.refresh-btn{
height:60px;
padding:0 30px;
border:none;
border-radius:18px;
font-size:16px;
font-weight:700;
cursor:pointer;
display:flex;
align-items:center;
gap:10px;
color:white;
}

.search-btn{
background:linear-gradient(135deg,#1565ff,#0047cc);
}

.refresh-btn{
background:linear-gradient(135deg,#16a34a,#15803d);
}

/* ================= INFO ================= */

.info-card{
background:white;
border-radius:24px;
padding:30px;
box-shadow:0 8px 25px rgba(0,0,0,0.06);
margin-bottom:30px;
}

.info-title{
display:flex;
align-items:center;
gap:12px;
font-size:28px;
font-weight:800;
color:#002b7f;
margin-bottom:30px;
}

.info-title i{
color:#ff6b00;
}

.info-grid{
display:grid;
grid-template-columns:repeat(4,1fr);
gap:20px;
}

.info-box{
background:#f8fbff;
padding:25px;
border-radius:18px;
border:1px solid #dbe4ff;
}

.info-box h4{
font-size:15px;
color:#666;
margin-bottom:12px;
}

.info-box p{
font-size:20px;
font-weight:800;
color:#111;
}

/* ================= TRACKING ================= */

.tracking-card{
background:white;
border-radius:24px;
padding:35px;
box-shadow:0 8px 25px rgba(0,0,0,0.06);
margin-bottom:30px;
}

.tracking-title{
display:flex;
align-items:center;
gap:12px;
font-size:30px;
font-weight:800;
color:#002b7f;
margin-bottom:45px;
}

.tracking-title i{
color:#ff6b00;
}

/* ================= TIMELINE ================= */

.timeline{
position:relative;
margin-left:30px;
}

.timeline::before{
content:'';
position:absolute;
left:25px;
top:0;
width:5px;
height:100%;
background:#dbe4ff;
border-radius:20px;
}

.step{
position:relative;
padding-left:90px;
margin-bottom:45px;
}

.step:last-child{
margin-bottom:0;
}

.step-icon{
position:absolute;
left:0;
top:5px;
width:55px;
height:55px;
border-radius:50%;
background:linear-gradient(135deg,#1565ff,#4d88ff);
display:flex;
align-items:center;
justify-content:center;
font-size:22px;
color:white;
z-index:2;
}

.step-content{
background:#f8fbff;
border:1px solid #d9e7ff;
padding:28px;
border-radius:22px;
}

.move-title{
font-size:24px;
font-weight:800;
margin-bottom:20px;
color:#111;
}

.move-grid{
display:grid;
grid-template-columns:repeat(2,1fr);
gap:18px;
margin-bottom:20px;
}

.move-box{
background:white;
padding:18px;
border-radius:14px;
border:1px solid #e6eeff;
}

.move-box h5{
font-size:14px;
color:#666;
margin-bottom:10px;
}

.move-box p{
font-size:17px;
font-weight:700;
color:#111;
word-break:break-word;
}

/* ================= STATUS ================= */

.status-badge{
display:inline-flex;
align-items:center;
gap:10px;
padding:12px 20px;
border-radius:30px;
font-weight:800;
font-size:15px;
}

.pending{
background:#e8f1ff;
color:#1565ff;
}

.read{
background:#eaf8ea;
color:#1f8d42;
}

.hold{
background:#fff5d9;
color:#d98b00;
}

.forwarded{
background:#efe6ff;
color:#7b2cff;
}

/* ================= EMPTY ================= */

.empty-box{
background:white;
padding:70px 30px;
border-radius:24px;
text-align:center;
box-shadow:0 8px 25px rgba(0,0,0,0.06);
}

.empty-box i{
font-size:80px;
color:#c4c4c4;
margin-bottom:25px;
}

.empty-box h2{
font-size:32px;
margin-bottom:15px;
color:#666;
}

.empty-box p{
font-size:17px;
color:#999;
}

/* ================= RESPONSIVE ================= */

@media(max-width:1100px){

.info-grid{
grid-template-columns:1fr 1fr;
}

.move-grid{
grid-template-columns:1fr;
}

}

@media(max-width:768px){

.page-header{
flex-direction:column;
gap:25px;
align-items:flex-start;
}

.search-form{
flex-direction:column;
}

.search-form input,
.search-form select,
.search-btn,
.refresh-btn{
width:100%;
}

.info-grid{
grid-template-columns:1fr;
}

.step{
padding-left:75px;
}

}

</style>

</head>

<body>

<div class="main-wrapper">

<!-- ================= HEADER ================= -->

<div class="page-header">

<div class="title-left">

<div class="title-icon">
<span class="icon icon-building mid-icon"></span>
</div>

<div class="title-content">
<h1>Tapal Tracking System</h1>
<p>Live division tracking workflow</p>
</div>

</div>

<div class="current-box">
<h3>Tracking Module</h3>
<p>NLCIL DESPATCH</p>
</div>

</div>

<!-- ================= SEARCH ================= -->

<div class="search-card">

<div class="search-title">
<span class="icon icon-search mid-icon"></span>
Track Tapal / Division
</div>

<form method="get"
action="tracking.asp"
class="search-form">

<input type="text"
name="tapal_no"
placeholder="Enter Tapal Number"
value="<%=tapalNo%>">

<select name="division_name">

<option value="">Select Division</option>

<option value="CIVIL">CIVIL</option>
<option value="CS">CS</option>
<option value="ES-I">ES-I</option>
<option value="ES-II">ES-II</option>
<option value="ES-III">ES-III</option>
<option value="ETM">ETM</option>
<option value="FINANCE">FINANCE</option>
<option value="HORTICULTURE">HORTICULTURE</option>
<option value="HR">HR</option>
<option value="ROADS">ROADS</option>
<option value="WSD">WSD</option>

</select>

<button type="submit" class="search-btn">
<span class="icon icon-track small-icon"></span>
Track
</button>

<button type="button"
class="refresh-btn"
onclick="window.location.href='tracking.asp'">

<span class="icon icon-refresh small-icon"></span>
Refresh

</button>

</form>

</div>

<%

' ================= TAPAL TRACK =================

If tapalNo <> "" Then

Set rsMain = conn.Execute( _
"SELECT * FROM outward_tapal WHERE tapal_no='" & Replace(tapalNo,"'","''") & "'")

If Not rsMain.EOF Then

%>

<!-- ================= INFO ================= -->

<div class="info-card">

<div class="info-title">
<span class="icon icon-file mid-icon"></span>
Tapal Information
</div>

<div class="info-grid">

<div class="info-box">
<h4>Tapal Number</h4>
<p><%=rsMain("tapal_no")%></p>
</div>

<div class="info-box">
<h4>Current Division</h4>
<p><%=rsMain("current_division")%></p>
</div>

<div class="info-box">
<h4>Tapal Status</h4>
<p><%=rsMain("tapal_status")%></p>
</div>

<div class="info-box">
<h4>Accepted Status</h4>
<p><%=rsMain("accepted_status")%></p>
</div>

</div>

</div>

<!-- ================= TIMELINE ================= -->

<div class="tracking-card">

<div class="tracking-title">
<span class="icon icon-route mid-icon"></span>
Movement Timeline
</div>

<div class="timeline">

<%

Set rsTrack = conn.Execute( _
"SELECT * FROM tapal_movement " & _
"WHERE tapal_id='" & Replace(tapalNo,"'","''") & "' " & _
"ORDER BY movement_id ASC")

If Not rsTrack.EOF Then

Do Until rsTrack.EOF

Dim statusClass
Dim statusText

If UCase(rsTrack("status")) = "PENDING" Then

    statusClass = "pending"
    statusText = "UNREAD"

ElseIf UCase(rsTrack("status")) = "READ" Then

    statusClass = "read"
    statusText = "READ"

ElseIf UCase(rsTrack("status")) = "HOLD" Then

    statusClass = "hold"
    statusText = "ON HOLD"

ElseIf UCase(rsTrack("status")) = "FORWARDED" Then

    statusClass = "forwarded"
    statusText = "FORWARDED"

Else

    statusClass = "pending"
    statusText = rsTrack("status")

End If

%>

<div class="step">

<div class="step-icon">
<span class="icon icon-check small-icon"></span>
</div>

<div class="step-content">

<div class="move-title">
<%=rsTrack("from_person")%> → <%=rsTrack("to_person")%>
</div>

<div class="move-grid">

<div class="move-box">
<h5>Move Date</h5>
<p><%=rsTrack("move_date")%></p>
</div>

<div class="move-box">
<h5>Move Time</h5>
<p><%=rsTrack("move_dttime")%></p>
</div>

<div class="move-box">
<h5>Remarks</h5>
<p><%=rsTrack("remarks")%></p>
</div>

<div class="move-box">
<h5>Status</h5>
<p><%=statusText%></p>
</div>

</div>

<div class="status-badge <%=statusClass%>">

<%

If statusText = "UNREAD" Then
Response.Write("<span class='icon icon-mail small-icon'></span>")

ElseIf statusText = "READ" Then
Response.Write("<span class='icon icon-read small-icon'></span>")

ElseIf statusText = "ON HOLD" Then
Response.Write("<span class='icon icon-hold small-icon'></span>")

Else
Response.Write("<span class='icon icon-send small-icon'></span>")
End If

%>

<%=statusText%>

</div>

</div>

</div>

<%

rsTrack.MoveNext
Loop

Else

%>

<div class="empty-box">
<span class="icon icon-close big-icon"></span>
<h2>No Tracking Found</h2>
<p>No movement records available</p>
</div>

<%

End If

%>

</div>

</div>

<%

Else

%>

<div class="empty-box">
<i class="fa-solid fa-circle-xmark"></i>
<h2>Tapal Not Found</h2>
<p>Invalid Tapal Number</p>
</div>

<%

End If

End If

%>

<%

' ================= DIVISION TRACK =================

If divisionName <> "" Then

Set rsDivision = conn.Execute( _
"SELECT * FROM tapal_movement " & _
"WHERE from_person='" & Replace(divisionName,"'","''") & "' " & _
"OR to_person='" & Replace(divisionName,"'","''") & "' " & _
"ORDER BY movement_id DESC")

%>

<div class="tracking-card">

<div class="tracking-title">
<span class="icon icon-building mid-icon"></span>
<%=divisionName%> Division Tracking
</div>

<div class="timeline">

<%

If Not rsDivision.EOF Then

Do Until rsDivision.EOF

%>

<div class="step">

<div class="step-icon">
<span class="icon icon-route small-icon"></span>
</div>

<div class="step-content">

<div class="move-title">
Tapal : <%=rsDivision("tapal_id")%>
</div>

<div class="move-grid">

<div class="move-box">
<h5>From Division</h5>
<p><%=rsDivision("from_person")%></p>
</div>

<div class="move-box">
<h5>To Division</h5>
<p><%=rsDivision("to_person")%></p>
</div>

<div class="move-box">
<h5>Status</h5>
<p><%=rsDivision("status")%></p>
</div>

<div class="move-box">
<h5>Remarks</h5>
<p><%=rsDivision("remarks")%></p>
</div>

<div class="move-box">
<h5>Date</h5>
<p><%=rsDivision("move_date")%></p>
</div>

<div class="move-box">
<h5>Time</h5>
<p><%=rsDivision("move_dttime")%></p>
</div>

</div>

</div>

</div>

<%

rsDivision.MoveNext
Loop

Else

%>

<div class="empty-box">
<i class="fa-solid fa-circle-xmark"></i>
<h2>No Movement Found</h2>
<p>No records available</p>
</div>

<%

End If

%>

</div>

</div>

<%

End If

If tapalNo = "" AND divisionName = "" Then

%>

<div class="empty-box">

<span class="icon icon-track big-icon"></span>

<h2>Track Your Tapal</h2>

<p>
Enter tapal number or select division to view movement history
</p>

</div>

<%

End If

%>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>
