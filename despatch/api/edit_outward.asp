<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Dim id
id = Request.QueryString("id")

Dim rs
Set rs = conn.Execute("SELECT * FROM outward_tapal WHERE tapal_no='" & Replace(id,"'","''") & "'")

' ================= UPDATE =================

If Request.Form("updateOutward") <> "" Then

    Dim sent_date
    Dim receiver
    Dim address
    Dim division_sending
    Dim stamp_value
    Dim ems_postal_no
    Dim tapal_type
    Dim zone_no
    Dim subject
    Dim sent_by
    Dim division
    Dim dispatch_no
    Dim tap_mode

    sent_date         = Request.Form("sent_date")
    receiver          = Request.Form("receiver")
    address           = Request.Form("address")
    division_sending  = Request.Form("division_sending")
    stamp_value       = Request.Form("stamp_value")
    ems_postal_no     = Request.Form("ems_postal_no")
    tapal_type        = Request.Form("tapal_type")
    zone_no           = Request.Form("zone_no")
    subject           = Request.Form("subject")
    sent_by           = Request.Form("sent_by")
    division          = Request.Form("division")
    dispatch_no       = Request.Form("dispatch_no")
    tap_mode          = Request.Form("tap_mode")

    conn.Execute "UPDATE outward_tapal SET " & _
    "sent_date='" & sent_date & "', " & _
    "receiver='" & Replace(receiver,"'","''") & "', " & _
    "address='" & Replace(address,"'","''") & "', " & _
    "division_sending='" & Replace(division_sending,"'","''") & "', " & _
    "stamp_value='" & stamp_value & "', " & _
    "ems_postal_no='" & Replace(ems_postal_no,"'","''") & "', " & _
    "tapal_type='" & Replace(tapal_type,"'","''") & "', " & _
    "zone_no='" & Replace(zone_no,"'","''") & "', " & _
    "subject='" & Replace(subject,"'","''") & "', " & _
    "sent_by='" & Replace(sent_by,"'","''") & "', " & _
    "division='" & Replace(division,"'","''") & "', " & _
    "dispatch_no='" & Replace(dispatch_no,"'","''") & "', " & _
    "tap_mode='" & Replace(tap_mode,"'","''") & "' " & _
    "WHERE tapal_no='" & Replace(id,"'","''") & "'"

    Response.Redirect("outward.asp")

End If

%>

<!DOCTYPE html>
<html>

<head>

<meta charset="UTF-8">

<title>Edit Outward Tapal</title>

<!--#include file="../includes/header.asp"-->

<style>

/* ================= UI ================= */

.popup-overlay{
width:100%;
min-height:100vh;
display:flex;
justify-content:center;
align-items:center;
padding:40px 0;
}

.form-container{
width:850px;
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
font-weight:600;
color:#222;
display:flex;
align-items:center;
gap:10px;
font-size:15px;
}

/* ================= ICON COLORS ================= */

.icon-date{color:#ff6b6b;}
.icon-name{color:#1265ff;}
.icon-address{color:#00c2ff;}
.icon-division{color:#8b5cf6;}
.icon-subject{color:#00b894;}
.icon-sentby{color:#ff4081;}
.icon-stamp{color:#ff9800;}
.icon-ems{color:#0ea5e9;}
.icon-type{color:#ec4899;}
.icon-zone{color:#22c55e;}
.icon-dispatch{color:#f97316;}
.icon-mode{color:#14b8a6;}

/* ================= INPUTS ================= */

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
✏️
</span>

<h1>Edit Outward Tapal</h1>

<p>Update outward tapal details</p>

</div>

<form method="post" action="edit_outward.asp?id=<%=id%>">

<div class="form-grid">

<!-- DATE -->

<div class="form-group">

<label>
<span class="icon-date">📅</span>
Date
</label>

<input type="date"
name="sent_date"
value="<%=rs("sent_date")%>"
max="<%=Year(Date()) & "-" & Right("0" & Month(Date()),2) & "-" & Right("0" & Day(Date()),2)%>"
required>

</div>

<!-- SENT BY -->

<div class="form-group">

<label>
<span class="icon-sentby">👔</span>
Sender Name (CPF NO)
</label>

<input type="text"
name="sent_by"
value="<%=rs("sent_by")%>"
required>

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
value="<%=rs("division")%>"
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

<textarea name="subject"
rows="4"
required><%=rs("subject")%></textarea>

</div>
<!-- ADDRESS -->

<div class="form-group full">

<label>
<span class="icon-address">📍</span>
Address
</label>

<textarea name="address"
rows="3"
required><%=rs("address")%></textarea>

</div>


<!-- RECEIVER -->

<div class="form-group">

<label>
<span class="icon-name">👤</span>
Receiver
</label>

<input type="text"
name="receiver"
value="<%=rs("receiver")%>"
required>

</div>

<!-- RECEIVER DIVISION -->

<div class="form-group">

<label>
<span class="icon-division">🏢</span>
Receiver Division
</label>

<input type="text"
name="division_sending"
value="<%=rs("division_sending")%>"
required>

</div>

<!-- DISPATCH NO -->

<div class="form-group">

<label>
<span class="icon-dispatch">#️⃣</span>
Despatch No
</label>

<input type="text"
name="dispatch_no"
value="<%=rs("dispatch_no")%>"
required>

</div>

<!-- TAP MODE -->

<div class="form-group">

<label>
<span class="icon-mode">📦</span>
Tapal Mode
</label>

<select name="tap_mode" required>

<option value="">Select</option>

<option value="Postal" <% If rs("tap_mode")="Postal" Then Response.Write("selected") End If %>>Postal</option>

<option value="Private Courier" <% If rs("tap_mode")="Private Courier" Then Response.Write("selected") End If %>>Private Courier</option>
<option value="Hand Delivery" <% If rs("tap_mode")="Hand Delivery" Then Response.Write("selected") End If %>>Hand delivery</option>

<option value="Speed Post" <% If rs("tap_mode")="Speed Post" Then Response.Write("selected") End If %>>Speed Post</option>

<option value="Direct" <% If rs("tap_mode")="Direct" Then Response.Write("selected") End If %>>Direct</option>

<option value="NLCIL Zone" <% If rs("tap_mode")="NLCIL Zone" Then Response.Write("selected") End If %>>NLCIL Zone</option>

<option value="Zone with Acknowledgement" <% If rs("tap_mode")="Zone with Acknowledgement" Then Response.Write("selected") End If %>>Zone with Acknowledgement</option>

</select>

</div>

<!-- STAMP -->

<div class="form-group">

<label>
<span class="icon-stamp">📬</span>
Stamp Value
</label>

<input type="text"
name="stamp_value"
value="<%=rs("stamp_value")%>"
required>

</div>

<!-- EMS -->

<div class="form-group">

<label>
<span class="icon-ems">✉️</span>
EMS Postal No
</label>

<input type="text"
name="ems_postal_no"
value="<%=rs("ems_postal_no")%>"
required>

</div>

<!-- TAPAL TYPE -->

<div class="form-group">

<label>
<span class="icon-type">🗂️</span>
Tapal Type
</label>

<select name="tapal_type" required>

<option value="">Select</option>

<option value="Postal" <% If rs("tapal_type")="Postal" Then Response.Write("selected") End If %>>Postal</option>

<option value="Private Courier" <% If rs("tapal_type")="Private Courier" Then Response.Write("selected") End If %>>Private Courier</option>

<option value="Hand Delivery" <% If rs("tap_mode")="Hand Delivery" Then Response.Write("selected") End If %>>Hand delivery</option>

<option value="Speed Post" <% If rs("tap_mode")="Speed Post" Then Response.Write("selected") End If %>>Speed Post</option>
<option value="Direct" <% If rs("tapal_type")="Direct" Then Response.Write("selected") End If %>>Direct</option>

<option value="NLCIL Zone" <% If rs("tapal_type")="NLCIL Zone" Then Response.Write("selected") End If %>>NLCIL Zone</option>

<option value="Zone with Acknowledgement" <% If rs("tapal_type")="Zone with Acknowledgement" Then Response.Write("selected") End If %>>Zone with Acknowledgement</option>

</select>

</div>

<!-- ZONE -->

<div class="form-group">

<label>
<span class="icon-zone">🗺️</span>
Zone No
</label>

<input type="text"
name="zone_no"
value="<%=rs("zone_no")%>"
required>

</div>



</div>

<div class="form-actions">

<button type="submit"
name="updateOutward"
value="1"
class="submit-btn">

<span class="icon-edit">✏️</span>

Update Outward

</button>

<button type="button"
class="cancel-btn"
onclick="window.location.href='outward.asp'">
<span class="icon-cancel">❌</span>
Cancel

</button>

</div>

</form>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>