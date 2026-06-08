<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

If Request.Form("saveTapal") <> "" Then

    Dim receive_dt, sender, division, subject, description
    Dim letter_source, tap_mode, reference_no, received_by
    Dim addressed_to, forward_to, tapal_type

    Dim rsTapal, nextNumber, newTapalNo

    receive_dt     = Trim(Request.Form("receive_dt"))
    sender         = Trim(Request.Form("sender"))
    division       = Trim(Request.Form("division"))
    subject        = Trim(Request.Form("subject"))
    description    = Trim(Request.Form("description"))
    letter_source  = Trim(Request.Form("letter_source"))
    tap_mode       = Trim(Request.Form("tap_mode"))
    reference_no   = Trim(Request.Form("reference_no"))
    received_by    = Trim(Request.Form("received_by"))
    addressed_to   = Trim(Request.Form("addressed_to"))
    forward_to     = Trim(Request.Form("forward_to"))
    tapal_type     = Trim(Request.Form("tapal_type"))

    If receive_dt <> "" And description <> "" Then

        ' AUTO TAPAL NUMBER
        Set rsTapal = conn.Execute("SELECT COUNT(*) + 1 AS total FROM inward_tapal")
        nextNumber = rsTapal("total")

        If nextNumber < 10 Then
            newTapalNo = "IN-0" & nextNumber
        Else
            newTapalNo = "IN-" & nextNumber
        End If

        ' INSERT
        conn.Execute "INSERT INTO inward_tapal(" & _
        "receive_dt, tapal_no, sender, division, subject, description, letter_source, tap_mode, reference_no, received_by, addressed_to, forwarded_to, tapal_type) VALUES('" & _
        receive_dt & "','" & newTapalNo & "','" & sender & "','" & division & "','" & subject & "','" & description & "','" & letter_source & "','" & tap_mode & "','" & reference_no & "','" & received_by & "','" & addressed_to & "','" & forward_to & "','" & tapal_type & "')"

        Response.Redirect("inward.asp")

    End If

End If

%>

<!DOCTYPE html>
<html lang="en">

<head>
<meta charset="UTF-8">
<title>Add Inward Tapal</title>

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


.popup-overlay{
width:100%;
min-height:100vh;
display:flex;
justify-content:center;
align-items:center;
padding:40px 0;
}

.form-container{
width:900px;
background:white;
border-radius:25px;
padding:35px;
box-shadow:0 10px 35px rgba(0,0,0,0.15);
position:relative;
overflow:hidden;
}

.form-container::before{
content:'';
position:absolute;
top:0;
left:0;
width:100%;
height:8px;
background:linear-gradient(to right,#ff9800,#ff4081,#1265ff);
}

.form-title{
text-align:center;
margin-bottom:25px;
}

.form-title i{
font-size:55px;
color:#ff9800;
background:#fff2e6;
width:90px;
height:90px;
border-radius:50%;
display:flex;
align-items:center;
justify-content:center;
margin:auto auto 15px;
}

.form-title h1{
font-size:30px;
color:#001b68;
margin-bottom:5px;
font-weight:700;
}

.form-grid{
display:grid;
grid-template-columns:1fr 1fr;
gap:20px;
}

.form-group{
display:flex;
flex-direction:column;
}

.form-group.full{
grid-column:1/3;
}

label{
margin-bottom:8px;
font-weight:600;
display:flex;
align-items:center;
gap:8px;
}

input, textarea, select{
padding:13px;
border:1px solid #ddd;
border-radius:10px;
font-size:15px;
background:#fafafa;
}

input:focus, textarea:focus, select:focus{
outline:none;
border-color:#ff9800;
background:#fff;
}

.form-actions{
margin-top:25px;
display:flex;
justify-content:center;
gap:15px;
}

.submit-btn{
background:linear-gradient(to right,#ff9800,#ff5e00);
color:white;
border:none;
padding:12px 25px;
border-radius:10px;
font-weight:600;
cursor:pointer;
display:flex;
align-items:center;
gap:8px;
}

.cancel-btn{
background:#005eff;
color:white;
border:none;
padding:12px 25px;
border-radius:10px;
font-weight:600;
cursor:pointer;
display:flex;
align-items:center;
gap:8px;
}

.icon-date{color:#ff6b6b;}
.icon-user{color:#16a34a;}
.icon-build{color:#00b894;}
.icon-sub{color:#ff9800;}
.icon-desc{color:#00c2ff;}
.icon-source{color:#ff4081;}
.icon-mode{color:#9c27b0;}
.icon-ref{color:#6f42c1;}
.icon-rec{color:#16a34a;}
.icon-addr{color:#ff5722;}
.icon-forward{color:#007bff;}
.icon-type{color:#ff9800;}

</style>

</head>

<body>

<div class="popup-overlay">

<div class="form-container">

<div class="form-title">

<span style="font-size:55px;color:#ff9800;background:#fff2e6;width:90px;height:90px;border-radius:50%;display:flex;align-items:center;justify-content:center;margin:auto auto 15px;">
📨
</span>

<h1>Add Inward Tapal</h1>

</div>

<form method="post" action="add_inward.asp">

<div class="form-grid">

<!-- DATE -->
<div class="form-group">

<label>
<span class="icon-date">📅</span>
Date
</label>

<input type="date" name="receive_dt"
max="<%=Year(Date()) & "-" & Right("0" & Month(Date()),2) & "-" & Right("0" & Day(Date()),2)%>"
required>

</div>

<!-- SENDER -->
<div class="form-group">

<label>
<span class="icon-user">👤</span>
Sender
</label>

<input type="text" name="sender">

</div>

<!-- DIVISION -->
<div class="form-group">

<label>
<span class="icon-build">🏢</span>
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
<div class="form-group">

<label>
<span class="icon-sub">📄</span>
Subject
</label>

<input type="text" name="subject">

</div>

<!-- DESCRIPTION -->
<div class="form-group full">

<label>
<span class="icon-desc">📝</span>
Description
</label>

<textarea name="description" rows="4" required></textarea>

</div>

<!-- LETTER SOURCE -->
<div class="form-group">

<label>
<span class="icon-source">✉️</span>
Letter Source
</label>

<input type="text" name="letter_source">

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

<!-- REFERENCE NO -->
<div class="form-group">

<label>
<span class="icon-ref">#️⃣</span>
Reference No
</label>

<input type="text" name="reference_no">

</div>

<!-- RECEIVED BY -->
<div class="form-group">

<label>
<span class="icon-rec">✅</span>
Received By
</label>

<input type="text" name="received_by">

</div>

<!-- ADDRESSED TO -->
<div class="form-group">

<label>
<span class="icon-addr">📘</span>
Addressed To
</label>

<input type="text" name="addressed_to">

</div>

<!-- FORWARDED TO -->
<div class="form-group">

<label>
<span class="icon-forward">📤</span>
Forwarded To
</label>

<input type="text" name="forward_to">

</div>

<!-- TAPAL TYPE -->
<div class="form-group">

<label>
<span class="icon-type">🏷️</span>
Tapal Type
</label>

<select name="tapal_type">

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

</div>

<!-- BUTTONS -->

<div class="form-actions">

<button type="submit"
name="saveTapal"
value="1"
class="submit-btn">

Save Tapal 💾

</button>

<button type="button"
class="cancel-btn"
onclick="window.location.href='inward.asp'">

Cancel

</button>

</div>

</form>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>