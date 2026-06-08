<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Dim id
id = Request.QueryString("id")

' ================= FETCH EXISTING DATA =================

Dim rs
Set rs = conn.Execute("SELECT * FROM inward_tapal WHERE tapal_no='" & id & "'")

' ================= UPDATE DATA =================

If Request.Form("updateTapal") <> "" Then

    Dim receive_dt, sender, division, subject, description
    Dim letter_source, tap_mode, reference_no, received_by
    Dim addressed_to, forward_to, tapal_type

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

    conn.Execute "UPDATE inward_tapal SET " & _
    "receive_dt='" & receive_dt & "', " & _
    "sender='" & sender & "', " & _
    "division='" & division & "', " & _
    "subject='" & subject & "', " & _
    "description='" & description & "', " & _
    "letter_source='" & letter_source & "', " & _
    "tap_mode='" & tap_mode & "', " & _
    "reference_no='" & reference_no & "', " & _
    "received_by='" & received_by & "', " & _
    "addressed_to='" & addressed_to & "', " & _
    "forwarded_to='" & forward_to & "', " & _
    "tapal_type='" & tapal_type & "' " & _
    "WHERE tapal_no='" & id & "'"

    Response.Redirect("inward.asp")

End If

%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">
<title>Edit Inward Tapal</title>

<!--#include file="../includes/header.asp"-->

<style>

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

.update-btn{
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
✏️
</span>
<h1>Edit Inward Tapal</h1>
</div>

<form method="post" action="edit_inward.asp?id=<%=id%>">

<div class="form-grid">

<!-- DATE -->
<div class="form-group">
<label><span class="icon-date">📅</span>Date</label>

<input type="date"
name="receive_dt"
value="<%=Year(rs("receive_dt")) & "-" & Right("0" & Month(rs("receive_dt")),2) & "-" & Right("0" & Day(rs("receive_dt")),2)%>"
max="<%=Year(Date()) & "-" & Right("0" & Month(Date()),2) & "-" & Right("0" & Day(Date()),2)%>"
required>

</div>

<!-- SENDER -->
<div class="form-group">
<label><span class="icon-user">👤</span>Sender</label>

<input type="text"
name="sender"
value="<%=rs("sender")%>">

</div>

<!-- DIVISION -->
<div class="form-group">
<label><span class="icon-build">🏢</span>Sender Division</label>

<input type="text"
name="division"
value="<%=rs("division")%>">

</div>

<!-- SUBJECT -->
<div class="form-group">
<label><span class="icon-sub">📄</span></i>Subject</label>

<input type="text"
name="subject"
value="<%=rs("subject")%>">

</div>

<!-- DESCRIPTION -->
<div class="form-group full">

<label>
<span class="icon-desc">📝</span>
Description
</label>

<textarea name="description"
rows="4"
required><%=rs("description")%></textarea>

</div>

<!-- LETTER SOURCE -->
<div class="form-group">
<label><span class="icon-source">✉️</span>Letter Source</label>

<input type="text"
name="letter_source"
value="<%=rs("letter_source")%>">

</div>

<!-- TAPAL MODE -->
<div class="form-group">
<label><span class="icon-mode">📦</span>Tapal Mode</label>

<select name="tap_mode">

<option value="">Select</option>

<option value="Postal" <% If rs("tap_mode")="Postal" Then Response.Write("selected") End If %>>Postal</option>

<option value="Private Courier" <% If rs("tap_mode")="Private Courier" Then Response.Write("selected") End If %>>Private Courier</option>

<option value="Hand Delivery" <% If rs("tap_mode")="Hand Delivery" Then Response.Write("selected") End If %>>Hand Delivery</option>
<option value="Speed Post" <% If rs("tap_mode")="Speed Post" Then Response.Write("selected") End If %>>Speed Post</option>

<option value="Direct" <% If rs("tap_mode")="Direct" Then Response.Write("selected") End If %>>Direct</option>

<option value="NLCIL Zone" <% If rs("tap_mode")="NLCIL Zone" Then Response.Write("selected") End If %>>NLCIL Zone</option>

<option value="Zone with Acknowledgement" <% If rs("tap_mode")="Zone with Acknowledgement" Then Response.Write("selected") End If %>>Zone with Acknowledgement</option>

</select>

</div>

<!-- REFERENCE NO -->
<div class="form-group">
<label>
<span class="icon-ref">#️⃣</span>
Reference No
</label>

<input type="text"
name="reference_no"
value="<%=rs("reference_no")%>">

</div>

<!-- RECEIVED BY -->
<div class="form-group">
<label><span class="icon-rec">✅</span>Received By</label>

<input type="text"
name="received_by"
value="<%=rs("received_by")%>">

</div>

<!-- ADDRESSED TO -->
<div class="form-group">
<label><span class="icon-addr">📒</span>Addressed To</label>

<input type="text"
name="addressed_to"
value="<%=rs("addressed_to")%>">

</div>

<!-- FORWARDED TO -->
<div class="form-group">
<label><span class="icon-forward">📤</span>Forwarded To</label>

<input type="text"
name="forward_to"
value="<%=rs("forwarded_to")%>">

</div>

<!-- TAPAL TYPE -->
<div class="form-group">
<label><span class="icon-type">🏷️</span></i>Tapal Type</label>

<select name="tapal_type">

<option value="">Select</option>

<option value="Postal" <% If rs("tapal_type")="Postal" Then Response.Write("selected") End If %>>Postal</option>

<option value="Private Courier" <% If rs("tapal_type")="Private Courier" Then Response.Write("selected") End If %>>Private Courier</option>

<option value="Hand Delivery" <% If rs("tap_mode")="Hand Delivery" Then Response.Write("selected") End If %>>Hand Delivery</option>
<option value="Speed Post" <% If rs("tap_mode")="Speed Post" Then Response.Write("selected") End If %>>Speed Post</option>
<option value="Direct" <% If rs("tapal_type")="Direct" Then Response.Write("selected") End If %>>Direct</option>

<option value="NLCIL Zone" <% If rs("tapal_type")="NLCIL Zone" Then Response.Write("selected") End If %>>NLCIL Zone</option>

<option value="Zone with Acknowledgement" <% If rs("tapal_type")="Zone with Acknowledgement" Then Response.Write("selected") End If %>>Zone with Acknowledgement</option>

</select>

</div>

</div>

<!-- BUTTONS -->

<div class="form-actions">

<button type="submit"
name="updateTapal"
value="1"
class="update-btn">

<span class="icon-edit">✏️</span>

Update Tapal

</button>

<button type="button"
class="cancel-btn"
onclick="window.location.href='inward.asp'">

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
