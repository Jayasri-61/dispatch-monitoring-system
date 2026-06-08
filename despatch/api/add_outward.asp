<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"--><%
On Error Resume Next

If Request.Form("saveOutward") <> "" Then

Dim sql
Dim sent_date
Dim stamp_value
Dim rsMax
Dim nextNumber
Dim newTapalNo

' ================= CHECK DB CONNECTION =================

If IsObject(conn) = False Then

    Response.Write "<h3 style='color:red'>Database Connection Failed</h3>"
    Response.End

End If

' ================= AUTO TAPAL NUMBER =================

Set rsMax = conn.Execute("SELECT MAX(CAST(REPLACE(tapal_no,'OU-','') AS INT)) AS maxid FROM outward_tapal")

If Err.Number <> 0 Then

    Response.Write "<h3 style='color:red'>AUTO NUMBER ERROR : " & Err.Description & "</h3>"
    Response.End

End If

If IsNull(rsMax("maxid")) Then
    nextNumber = 1
Else
    nextNumber = CLng(rsMax("maxid")) + 1
End If

If nextNumber < 10 Then
    newTapalNo = "OU-0" & nextNumber
Else
    newTapalNo = "OU-" & nextNumber
End If

' ================= DATE =================

sent_date = Request.Form("sent_date")

' ================= STAMP VALUE =================

If Trim(Request.Form("stamp_value")) = "" Then
    stamp_value = 0
Else
    stamp_value = CDbl(Request.Form("stamp_value"))
End If

' ================= INSERT OUTWARD TAPAL =================

sql = "INSERT INTO outward_tapal (" & _
"tapal_no," & _
"sent_date," & _
"receiver," & _
"subject," & _
"division," & _
"sent_by," & _
"tap_mode," & _
"dispatch_no," & _
"address," & _
"division_sending," & _
"stamp_value," & _
"ems_postal_no," & _
"tapal_type," & _
"zone_no," & _
"status_flag," & _
"current_division," & _
"previous_division," & _
"tapal_status," & _
"pending_division," & _
"accepted_status," & _
"final_holder" & _
") VALUES (" & _
"'" & newTapalNo & "'," & _
"'" & sent_date & "'," & _
"'" & Replace(Request.Form("receiver"),"'","''") & "'," & _
"'" & Replace(Request.Form("subject"),"'","''") & "'," & _
"'" & Replace(Request.Form("division"),"'","''") & "'," & _
"'" & Replace(Request.Form("sent_by"),"'","''") & "'," & _
"'" & Replace(Request.Form("tap_mode"),"'","''") & "'," & _
"'" & Replace(Request.Form("dispatch_no"),"'","''") & "'," & _
"'" & Replace(Request.Form("address"),"'","''") & "'," & _
"'" & Replace(Request.Form("division_sending"),"'","''") & "'," & _
stamp_value & "," & _
"'" & Replace(Request.Form("ems_postal_no"),"'","''") & "'," & _
"'" & Replace(Request.Form("tapal_type"),"'","''") & "'," & _
"'" & Replace(Request.Form("zone_no"),"'","''") & "'," & _
"'A'," & _
"'" & Replace(Request.Form("division_sending"),"'","''") & "'," & _
"'" & Replace(Request.Form("division"),"'","''") & "'," & _
"'WAITING'," & _
"'" & Replace(Request.Form("division_sending"),"'","''") & "'," & _
"'PENDING'," & _
"NULL" & _
")"

conn.Execute sql

If Err.Number <> 0 Then

    Response.Write "<h3 style='color:red'>INSERT ERROR : " & Err.Description & "</h3>"
    Response.Write "<br><br>"
    Response.Write sql
    Response.End

End If

' ================= INSERT MOVEMENT =================

sql = "INSERT INTO tapal_movement (" & _
"tapal_id," & _
"tapal_type," & _
"from_person," & _
"to_person," & _
"move_date," & _
"move_dttime," & _
"remarks," & _
"status" & _
") VALUES (" & _
"'" & newTapalNo & "'," & _
"'OUTWARD'," & _
"'" & Replace(Request.Form("division"),"'","''") & "'," & _
"'" & Replace(Request.Form("division_sending"),"'","''") & "'," & _
"'" & Date() & "'," & _
"'" & Now() & "'," & _
"'Waiting For Acceptance'," & _
"'PENDING'" & _
")"

conn.Execute sql

If Err.Number <> 0 Then

    Response.Write "<h3 style='color:red'>MOVEMENT ERROR : " & Err.Description & "</h3>"
    Response.End

End If

Response.Redirect("outward.asp")

End If
%>




<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<title>Add Outward Tapal</title>

<!--#include file="../includes/header.asp"-->

<style>

/* ================= ZOOM FIX ================= */

html{
    zoom:80%;
}

@-moz-document url-prefix() {
    body{
        transform:scale(0.8);
        transform-origin:top left;
        width:125%;
    }
}

/* ================= BODY ================= */

body{
    margin:0;
    padding:0;
    font-family:Arial, sans-serif;
    background:#f1f5f9;
}

/* ================= DARK MODE ================= */

body.dark-mode .card,
body.dark-mode .chart-box{
    background:#1e293b !important;
    color:white !important;
}

body.dark-mode h1,
body.dark-mode h2,
body.dark-mode h3,
body.dark-mode h4,
body.dark-mode h5,
body.dark-mode p,
body.dark-mode span,
body.dark-mode small,
body.dark-mode label{
    color:white !important;
}


/* ================= POPUP ================= */

.popup-overlay{
width:100%;
min-height:100vh;
display:flex;
justify-content:center;
align-items:center;
padding:40px 0;
}

/* ================= FORM BOX ================= */

.form-container{
width:850px;
background:white;
border-radius:25px;
padding:35px;
box-shadow:0 10px 35px rgba(0,0,0,0.15);
position:relative;
overflow:hidden;
}

/* TOP COLOR BAR */

.form-container::before{
content:'';
position:absolute;
top:0;
left:0;
width:100%;
height:8px;
background:linear-gradient(to right,#ff9800,#ff4081,#1265ff);
}

/* ================= TITLE ================= */

.form-title{
text-align:center;
margin-bottom:30px;
}

.form-title i{
font-size:60px;
color:#ff9800;
background:#fff2e6;
width:100px;
height:100px;
border-radius:50%;
display:flex;
align-items:center;
justify-content:center;
margin:auto auto 20px;
}

.form-title h1{
font-size:34px;
color:#001b68;
margin-bottom:10px;
font-weight:700;
}

.form-title p{
color:#666;
font-size:15px;
}

/* ================= GRID ================= */

.form-grid{
display:grid;
grid-template-columns:1fr 1fr;
gap:22px;
}

.form-group{
display:flex;
flex-direction:column;
}

.form-group.full{
grid-column:1/3;
}

/* ================= LABEL ================= */

.form-group label{
margin-bottom:10px;
font-weight:500;
color:#222;
display:flex;
align-items:center;
gap:10px;
font-size:16px;
}

/* ================= ICON COLORS ================= */

.icon-date{color:#ff6b6b;}
.icon-name{color:#1265ff;}
.icon-address{color:#00c2ff;}
.icon-division{color:#8b5cf6;}
.icon-stamp{color:#f59e0b;}
.icon-ems{color:#0ea5e9;}
.icon-type{color:#ec4899;}
.icon-zone{color:#22c55e;}
.icon-subject{color:#00b894;}
.icon-sent{color:#ff4081;}
.icon-mode{color:#14b8a6;}
.icon-dispatch{
color:#f97316;
}
/* ================= INPUT ================= */

.form-group input,
.form-group textarea,
.form-group select{
padding:15px;
border:1px solid #d8d8d8;
border-radius:12px;
font-size:15px;
background:#fafafa;
transition:0.3s;
}

.form-group input:focus,
.form-group textarea:focus,
.form-group select:focus{
border-color:#ff9800;
background:white;
box-shadow:0 0 0 4px rgba(255,152,0,0.1);
}

.form-group textarea{
resize:none;
}

/* ================= BUTTONS ================= */

.form-actions{
margin-top:35px;
display:flex;
justify-content:center;
gap:20px;
}

.submit-btn{
background:linear-gradient(to right,#ff9800,#ff5e00);
color:white;
border:none;
padding:15px 28px;
border-radius:12px;
font-size:15px;
cursor:pointer;
font-weight:600;
display:flex;
align-items:center;
gap:10px;
}

.cancel-btn{
background:#005eff;
color:white;
border:none;
padding:15px 28px;
border-radius:12px;
font-size:15px;
cursor:pointer;
font-weight:600;
}

</style>

</head>

<body>

<div class="popup-overlay">

<div class="form-container">

<div class="form-title">

<span style="font-size:60px;color:#ff9800;background:#fff2e6;width:100px;height:100px;border-radius:50%;display:flex;align-items:center;justify-content:center;margin:auto auto 20px;">
📤
</span>

<h1>Add Outward Tapal</h1>

<p>Enter dispatch details</p>

</div>

<form method="post" action="add_outward.asp">

<div class="form-grid">

<!-- DATE -->

<div class="form-group">

<label>
<span class="icon-date">📅</span>
Date
</label>

<input type="date"
name="sent_date"
max="<%=Year(Date()) & "-" & Right("0" & Month(Date()),2) & "-" & Right("0" & Day(Date()),2)%>"
required>

</div>

<!-- SENT BY -->

<div class="form-group">

<label>
<span class="icon-sent">👔</span>
Sender Name(CPF No)
</label>

<input type="text" name="sent_by" required>

</div>

<!-- DIVISION -->

<div class="form-group">

<label>
<span class="icon-division">🏢</span>
Sender Division
</label>

<input type="text"
name="division"
list="divisionList"
placeholder="Select or Type Division"
required>

<datalist id="divisionList">
<option value="CIVIL">
<option value="CS">
<option value="ES-I">
<option value="ES-II">
<option value="ES-III">
<option value="ETM">
<option value="FINANCE">
<option value="HORTICULTURE">
<option value="HR">
<option value="ROADS">
<option value="WSD">

</datalist>

</div>

<!-- SUBJECT -->

<div class="form-group full">

<label>
<span class="icon-subject">📄</span>
Subject
</label>

<textarea name="subject" rows="4" required></textarea>

</div>

<!-- ADDRESS -->

<div class="form-group full">

<label>
<span class="icon-address">📍</span>
Address
</label>

<textarea name="address" rows="3" required></textarea>

</div>

<!-- DESPATCH NO -->

<div class="form-group">

<label>
<span class="icon-dispatch">#️⃣</span>
Despatch No
</label>

<input type="text"
name="dispatch_no"
required>

</div>

<!-- TAPAL MODE -->

<div class="form-group">

<label>
<span class="icon-mode">📦</span>
Tapal Mode
</label>

<select name="tap_mode">

<option value="">Select</option>
<option>Postal</option>
<option>Private Courier</option>
<option>Hand Delivery</option>
<option>Speed Post</option>
<option>Direct</option>
<option>NLCIL Zone</option>
<option>Zone with Acknowledgement</option>

</select>

</div>

<!-- RECEIVER -->

<div class="form-group">

<label>
<span class="icon-name">👤</span>
Receiver
</label>

<input type="text" name="receiver" required>

</div>

<!-- RECEIVER DIVISION -->

<div class="form-group">

<label>
<span class="icon-division">🏢</span>
Receiver Division
</label>

<select name="division_sending" required>

<option value="">Select</option>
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

</div>

<!-- STAMP -->

<div class="form-group">

<label>
<span class="icon-stamp">📬</span>
Stamp Value
</label>

<input type="number" step="0.01" name="stamp_value" required>

</div>

<!-- EMS -->

<div class="form-group">

<label>
<span class="icon-ems">✉️</span>
EMS Postal No
</label>

<input type="text" name="ems_postal_no" required>

</div>

<!-- TAPAL TYPE -->

<div class="form-group">

<label>
<span class="icon-type">🗂️</span>
Tapal Type
</label>

<select name="tapal_type" required>

<option value="">Select</option>
<option>Postal</option>
<option>Private Courier</option>
<option>Hand Delivery</option>
<option>Speed Post</option>
<option>Direct</option>
<option>NLCIL Zone</option>
<option>Zone with Acknowledgement</option>

</select>

</div>

<!-- ZONE -->

<div class="form-group">

<label>
<span class="icon-zone">🗺️</span>
Zone No
</label>

<input type="text" name="zone_no" required>

</div>

</div>

<div class="form-actions">

<button type="submit"
name="saveOutward"
value="1"
class="submit-btn">

Save Tapal 💾

</button>

<button type="button"
class="cancel-btn"
onclick="window.location.href='outward.asp'">

Cancel

</button>

</div>

</form>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>
