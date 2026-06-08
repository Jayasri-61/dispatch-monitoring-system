<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Dim moduleType
Dim tapalNo
Dim fromDate
Dim toDate
Dim letterSource
Dim addressedTo
Dim tapalType

Dim sql
Dim rs

moduleType   = Trim(Request("module_type"))
tapalNo      = Trim(Request("tapal_no"))
fromDate     = Trim(Request("from_date"))
toDate       = Trim(Request("to_date"))
letterSource = Trim(Request("letter_source"))
addressedTo  = Trim(Request("addressed_to"))
tapalType    = Trim(Request("tapal_type"))

sql = ""

' ================= SEARCH =================

If moduleType <> "" Then

    ' ================= INWARD =================

    If moduleType = "Inward" Then

        sql = "SELECT * FROM inward_tapal WHERE status_flag <> 'D' "

        ' SEARCH BY TAPAL NO
        If tapalNo <> "" Then
            sql = sql & " AND tapal_no LIKE '%" & Replace(tapalNo,"'","''") & "%'"
        End If

        ' FROM DATE
        If fromDate <> "" Then
            sql = sql & " AND receive_dt >= '" & fromDate & "'"
        End If

        ' TO DATE
        If toDate <> "" Then
            sql = sql & " AND receive_dt <= '" & toDate & "'"
        End If

        ' LETTER SOURCE
        If letterSource <> "" Then
            sql = sql & " AND sender LIKE '%" & Replace(letterSource,"'","''") & "%'"
        End If

        ' ADDRESSED TO
        If addressedTo <> "" Then
            sql = sql & " AND division LIKE '%" & Replace(addressedTo,"'","''") & "%'"
        End If

        ' TAPAL TYPE
        If tapalType <> "" Then
            sql = sql & " AND tap_mode='" & Replace(tapalType,"'","''") & "'"
        End If

        sql = sql & " ORDER BY receive_dt DESC"

    End If

    ' ================= OUTWARD =================

    If moduleType = "Outward" Then

        sql = "SELECT * FROM outward_tapal WHERE status_flag <> 'D' "

        ' SEARCH BY TAPAL NO
        If tapalNo <> "" Then
            sql = sql & " AND tapal_no LIKE '%" & Replace(tapalNo,"'","''") & "%'"
        End If

        ' FROM DATE
        If fromDate <> "" Then
            sql = sql & " AND sent_date >= '" & fromDate & "'"
        End If

        ' TO DATE
        If toDate <> "" Then
            sql = sql & " AND sent_date <= '" & toDate & "'"
        End If

        ' LETTER SOURCE / RECEIVER
        If letterSource <> "" Then
            sql = sql & " AND receiver LIKE '%" & Replace(letterSource,"'","''") & "%'"
        End If

        ' ADDRESSED TO / DIVISION
        If addressedTo <> "" Then
            sql = sql & " AND division LIKE '%" & Replace(addressedTo,"'","''") & "%'"
        End If

        ' TAPAL TYPE
        If tapalType <> "" Then
            sql = sql & " AND tapal_type='" & Replace(tapalType,"'","''") & "'"
        End If

        sql = sql & " ORDER BY sent_date DESC"

    End If

    Set rs = conn.Execute(sql)

End If

%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<title>Advanced Search Reports</title>

<!--#include file="../includes/header.asp"-->

<style>

/* ================= MAIN ================= */

.content{
padding:25px;
}

/* ================= TITLE ================= */

.page-title{
display:flex;
align-items:center;
gap:13px;
font-size:34px;
font-weight:800;
color:#012166;
margin-bottom:8px;
}

.page-title i{
font-size:40px;
color:#012063;
}

.sub-title{
color:#6b7280;
font-size:15px;
margin-bottom:25px;
}

/* ================= SEARCH CARD ================= */

.search-card{
background:white;
border-radius:24px;
padding:30px;
box-shadow:0 4px 18px rgba(0,0,0,0.08);
margin-bottom:30px;
position:relative;
overflow:hidden;
}

.search-card::before{
content:'';
position:absolute;
top:0;
left:0;
width:100%;
height:7px;
background:linear-gradient(to right,#ff9800,#ff4081,#1265ff);
}

/* ================= GRID ================= */

.form-grid{
display:grid;
grid-template-columns:repeat(3,1fr);
gap:22px;
margin-top:20px;
}

.form-group{
display:flex;
flex-direction:column;
}

.form-group.full{
grid-column:1/4;
}

.form-group label{
margin-bottom:10px;
font-size:15px;
font-weight:700;
color:#222;
display:flex;
align-items:center;
gap:10px;
}

.form-group label i{
font-size:17px;
}

/* ================= ICON COLORS ================= */

.icon-module{color:#7c3aed;}
.icon-tapal{color:#2563eb;}
.icon-date{color:#ef4444;}
.icon-source{color:#f59e0b;}
.icon-address{color:#06b6d4;}
.icon-type{color:#ec4899;}

/* ================= INPUT ================= */

.form-group input,
.form-group select{
padding:15px;
border:1px solid #ddd;
border-radius:14px;
font-size:15px;
background:#fafafa;
outline:none;
transition:0.3s;
}

.form-group input:focus,
.form-group select:focus{
border-color:#7c3aed;
background:white;
box-shadow:0 0 0 4px rgba(124,58,237,0.12);
}

/* ================= BUTTONS ================= */

.button-row{
margin-top:28px;
display:flex;
justify-content:flex-end;
gap:18px;
}

.search-btn{
background:linear-gradient(135deg,#16a34a,#15803d);
color:white;
border:none;
padding:15px 28px;
border-radius:14px;
font-size:15px;
font-weight:700;
cursor:pointer;
display:flex;
align-items:center;
gap:10px;
transition:0.3s;
}

.search-btn:hover{
transform:translateY(-2px);
}

.reset-btn{
background:linear-gradient(to right,#ff9800,#ff5e00);
color:white;
border:none;
padding:15px 28px;
border-radius:14px;
font-size:15px;
font-weight:700;
cursor:pointer;
display:flex;
align-items:center;
gap:10px;
transition:0.3s;
text-decoration:none;
}

.reset-btn:hover{
transform:translateY(-2px);
}

/* ================= TABLE ================= */

.table-box{
background:white;
border-radius:22px;
overflow:auto;
box-shadow:0 3px 12px rgba(0,0,0,0.08);
}

.table-header{
padding:20px 25px;
border-bottom:1px solid #eee;
display:flex;
justify-content:space-between;
align-items:center;
}

.table-header h3{
font-size:24px;
color:#111827;
}

table{
width:100%;
border-collapse:collapse;
min-width:1400px;
}

table th{
padding:16px;
background:linear-gradient(to right,#7c3aed,#2563eb);
color:white;
font-size:14px;
text-align:left;
white-space:nowrap;
}

table td{
padding:15px;
border-bottom:1px solid #eee;
font-size:14px;
white-space:nowrap;
}

table tr:hover{
background:#f9fafb;
}

.empty{
padding:35px;
text-align:center;
font-size:16px;
font-weight:700;
color:#777;
}

/* ================= BADGES ================= */

.badge{
padding:7px 14px;
border-radius:30px;
font-size:12px;
font-weight:700;
display:inline-block;
}

.normal{
background:#dbeafe;
color:#2563eb;
}

.urgent{
background:#fee2e2;
color:#dc2626;
}

.confidential{
background:#fce7f3;
color:#be185d;
}

/* ================= RESPONSIVE ================= */

@media(max-width:1200px){

.form-grid{
grid-template-columns:1fr 1fr;
}

}

@media(max-width:768px){

.form-grid{
grid-template-columns:1fr;
}

.form-group.full{
grid-column:auto;
}

.button-row{
flex-direction:column;
}

}

</style>

</head>

<body>

<div class="content">

<!-- ================= TITLE ================= -->

<div class="page-title">
📊 Search Tapal
</div>

<div class="sub-title">
Search and filter inward & outward tapal records instantly
</div>

<!-- ================= SEARCH CARD ================= -->

<div class="search-card">

<form method="get" action="reports.asp">

<div class="form-grid">

<!-- MODULE -->

<div class="form-group">

<label>
🗂️
Select Module
</label>

<select name="module_type" required>

<option value="">Choose Module</option>

<option value="Inward"
<% If moduleType="Inward" Then Response.Write("selected") End If %>>
Inward Tapal
</option>

<option value="Outward"
<% If moduleType="Outward" Then Response.Write("selected") End If %>>
Outward Tapal
</option>

</select>

</div>

<!-- TAPAL NO -->

<div class="form-group">

<label>
🔢
Tapal Number
</label>

<input type="text"
name="tapal_no"
placeholder="Enter Tapal No"
value="<%=tapalNo%>">

</div>

<!-- TAPAL TYPE -->

<div class="form-group">

<label>
🏷️
Tapal Type
</label>

<select name="tapal_type">

<option value="">All Types</option>

<option value="Postal">Postal</option>
<option value="Private Courire">Private Courire</option>
<option value="Direct">Direct</option>
<option value="NLCIL Zone">NLCIL Zone</option>
<option value="Zone with Acknowledgement">Zone with Acknowledgement</option>

</select>

</div>

<!-- FROM DATE -->

<div class="form-group">

<label>
📅
From Date
</label>

<input type="date"
name="from_date"
value="<%=fromDate%>">

</div>

<!-- TO DATE -->

<div class="form-group">

<label>
📅
To Date
</label>

<input type="date"
name="to_date"
value="<%=toDate%>">

</div>

<!-- LETTER SOURCE -->

<div class="form-group">

<label>
📨
Letter Source / Receiver
</label>

<input type="text"
name="letter_source"
placeholder="Enter Source"
value="<%=letterSource%>">

</div>

<!-- ADDRESSED TO -->

<div class="form-group full">

<label>
🏢
Addressed To / Division
</label>

<input type="text"
name="addressed_to"
placeholder="Enter Division / Addressed To"
value="<%=addressedTo%>">

</div>

</div>

<div class="button-row">

<button type="submit" class="search-btn">
🔍
Search Tapal
</button>

<a href="reports.asp" class="reset-btn">
🔄
Reset
</a>

</div>

</form>

</div>

<!-- ================= RESULTS ================= -->

<%

If moduleType <> "" Then

%>

<div class="table-box">

<div class="table-header">

<h3>
📋
Search Results
</h3>

<div style="display:flex; gap:12px;">

<a href="export_excel.asp?module_type=<%=moduleType%>&tapal_no=<%=Server.URLEncode(tapalNo)%>&from_date=<%=fromDate%>&to_date=<%=toDate%>&letter_source=<%=Server.URLEncode(letterSource)%>&addressed_to=<%=Server.URLEncode(addressedTo)%>&tapal_type=<%=Server.URLEncode(tapalType)%>"
style="
background:linear-gradient(to right,#22c55e,#16a34a);
color:white;
padding:12px 18px;
border-radius:12px;
text-decoration:none;
font-size:14px;
font-weight:700;
display:flex;
align-items:center;
gap:8px;
">

📗
Export Excel

</a>

<a href="export_pdf.asp?module_type=<%=moduleType%>&tapal_no=<%=Server.URLEncode(tapalNo)%>&from_date=<%=fromDate%>&to_date=<%=toDate%>&letter_source=<%=Server.URLEncode(letterSource)%>&addressed_to=<%=Server.URLEncode(addressedTo)%>&tapal_type=<%=Server.URLEncode(tapalType)%>"
style="
background:linear-gradient(to right,#ef4444,#dc2626);
color:white;
padding:12px 18px;
border-radius:12px;
text-decoration:none;
font-size:14px;
font-weight:700;
display:flex;
align-items:center;
gap:8px;
">

📕
Export PDF

</a>

</div>

</div>

<table>

<%

If moduleType = "Inward" Then

%>

<tr>
<th>SI NO</th>
<th>Date</th>
<th>Tapal No</th>
<th>Reference No</th>
<th>Letter Source</th>
<th>Description</th>
<th>Addressed To</th>
<th>Tapal Type</th>
<th>Forward To</th>
</tr>

<%

If Not rs.EOF Then

Dim i
i = 1

Do Until rs.EOF

Dim inwardClass

inwardClass = "normal"

If LCase(rs("tap_mode")) = "urgent" Then
    inwardClass = "urgent"
End If

If LCase(rs("tap_mode")) = "confidential" Then
    inwardClass = "confidential"
End If

%>

<tr>

<td><%=i%></td>
<td><%=rs("receive_dt")%></td>
<td><%=rs("tapal_no")%></td>
<td><%=rs("reference_no")%></td>
<td><%=rs("sender")%></td>
<td><%=rs("subject")%></td>
<td><%=rs("division")%></td>

<td>
<span class="badge <%=inwardClass%>">
<%=rs("tap_mode")%>
</span>
</td>

<td><%=rs("received_by")%></td>

</tr>

<%

i = i + 1
rs.MoveNext
Loop

Else

%>

<tr>
<td colspan="9" class="empty">
No inward tapal records found
</td>
</tr>

<%
End If

End If

If moduleType = "Outward" Then

%>

<tr>
<th>SI NO</th>
<th>Date</th>
<th>Tapal No</th>
<th>Receiver</th>
<th>Subject</th>
<th>Division</th>
<th>Dispatch No</th>
<th>EMS No</th>
<th>Tapal Type</th>
<th>Zone No</th>
</tr>

<%

If Not rs.EOF Then

Dim j
j = 1

Do Until rs.EOF

%>

<tr>

<td><%=j%></td>
<td><%=rs("sent_date")%></td>
<td><%=rs("tapal_no")%></td>
<td><%=rs("receiver")%></td>
<td><%=rs("subject")%></td>
<td><%=rs("division")%></td>
<td><%=rs("dispatch_no")%></td>
<td><%=rs("ems_postal_no")%></td>
<td><%=rs("tapal_type")%></td>
<td><%=rs("zone_no")%></td>

</tr>

<%

j = j + 1
rs.MoveNext
Loop

Else

%>

<tr>
<td colspan="10" class="empty">
No outward tapal records found
</td>
</tr>

<%
End If

End If

%>

</table>

</div>

<%
End If
%>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>