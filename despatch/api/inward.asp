<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

' ================= SOFT DELETE =================

If Request.QueryString("delete") <> "" Then

    conn.Execute "UPDATE inward_tapal SET status_flag='D' WHERE tapal_no='" & Request.QueryString("delete") & "'"

    Response.Redirect("inward.asp")

End If

' ================= PAGINATION =================

Dim page
Dim rows
Dim totalRecords
Dim totalPages
Dim startRecord
Dim rs
Dim query
Dim count

page = Request.QueryString("page")

If page = "" Or Not IsNumeric(page) Then
    page = 1
Else
    page = CInt(page)
End If

rows = Request.QueryString("rows")

If rows = "" Or Not IsNumeric(rows) Then
    rows = 5
Else
    rows = CInt(rows)
End If

If rows <= 0 Then
    rows = 5
End If

Dim rsCount

Set rsCount = conn.Execute("SELECT COUNT(*) AS total FROM inward_tapal WHERE status_flag <> 'D'")

If Not rsCount.EOF Then
    totalRecords = rsCount("total")
Else
    totalRecords = 0
End If

If totalRecords Mod rows = 0 Then
    totalPages = totalRecords \ rows
Else
    totalPages = (totalRecords \ rows) + 1
End If

If totalPages <= 0 Then
    totalPages = 1
End If

If page > totalPages Then
    page = totalPages
End If

If page <= 0 Then
    page = 1
End If

startRecord = (page - 1) * rows

query = "SELECT TOP " & rows & " * FROM inward_tapal WHERE tapal_no NOT IN (" & _
        "SELECT TOP " & startRecord & " tapal_no FROM inward_tapal WHERE status_flag <> 'D' ORDER BY tapal_no DESC" & _
        ") AND status_flag <> 'D' ORDER BY tapal_no DESC"

Set rs = conn.Execute(query)

count = totalRecords - startRecord

%>

<!DOCTYPE html>
<html>

<head>

<title>Inward Tapals</title>

<!--#include file="../includes/header.asp"-->

<style>

.content{
padding:25px;
}

/* HEADER */

.page-header{
display:flex;
justify-content:space-between;
align-items:center;
margin-bottom:20px;
}

.page-header h2{
font-size:28px;
color:#ff5e00;
margin-bottom:25px;
display:flex;
align-items:center;
gap:12px;
font-weight:800;
}

/* ADD BUTTON */

.add-btn{
background:linear-gradient(to right,#ff9800,#ff5e00);
color:white;
border:none;
padding:12px 20px;
border-radius:12px;
cursor:pointer;
font-size:15px;
font-weight:700;
display:flex;
align-items:center;
gap:10px;
}

/* TABLE */

.table-box{
background:white;
border-radius:18px;
overflow-x:auto;
box-shadow:0 3px 10px rgba(0,0,0,0.08);
}

table{
width:100%;
border-collapse:collapse;
min-width:1000px;
}

table th{
background:#f4f6fb;
padding:15px;
text-align:left;
white-space:nowrap;
font-weight:800;
}

table td{
padding:15px;
border-bottom:1px solid #eee;
white-space:nowrap;
font-weight:600;
}

/* ACTION ICONS */

.action-icons{
display:flex;
gap:15px;
}

.edit{color:#16a34a;}
.delete{color:#ff2d2d;}

.icon-btn{
color: #ff2d2d;
font-size:18px;
cursor:pointer;
}

/* PAGINATION */

.pagination-container{
display:flex;
justify-content:space-between;
align-items:center;
margin-top:20px;
flex-wrap:wrap;
gap:15px;
}

.rows-box,
.page-box{
display:flex;
align-items:center;
gap:10px;
}

.rows-box input,
.page-box input{
width:70px;
padding:10px;
border:1px solid #ccc;
border-radius:10px;
text-align:center;
font-weight:700;
}

.apply-btn,
.page-btn{
background:linear-gradient(to right,#ff9800,#ff5e00);
color:white;
border:none;
padding:10px 14px;
border-radius:10px;
cursor:pointer;
font-weight:700;
text-decoration:none;
display:flex;
align-items:center;
justify-content:center;
}

.page-text{
font-size:15px;
font-weight:800;
color:#001b68;
}

</style>

</head>

<body>

<div class="content">


<!-- HEADER -->

<div class="page-header">

<h2>

<span style="color:#ff9800;">📥</span>
Inward Tapals

</h2>

<button class="add-btn"
onclick="window.location.href='add_inward.asp'">

<span>➕</span>
Add New Tapal

</button>

</div>

<!-- TABLE -->

<div class="table-box">

<table>

<tr>
<th>SI No</th>
<th>Date</th>
<th>Tapal No</th>
<th>Sender</th>
<th>Sender Division</th>
<th>Subject</th>
<th>Description</th>
<th>Letter Source</th>
<th>Tapal mode</th>
<th>Reference no</th>
<th>Received By</th>
<th>Addressed To</th>
<th>Forwarded To</th>
<th>Tapal Type</th>
<th>Action</th>
</tr>

<%

Do Until rs.EOF

%>

<tr>

<td><%=count%></td>

<td>
<%=Day(rs("receive_dt")) & "-" & Right("0" & Month(rs("receive_dt")),2) & "-" & Year(rs("receive_dt"))%>
</td>

<td><%=rs("tapal_no")%></td>

<td><%=rs("sender")%></td>

<td><%=rs("division")%></td>

<td><%=rs("subject")%></td>

<td><%=rs("description")%></td>

<td><%=rs("letter_source")%></td>

<td><%=rs("tap_mode")%></td>

<td><%=rs("reference_no")%></td>

<td><%=rs("received_by")%></td>

<td><%=rs("addressed_to")%></td>

<td><%=rs("forwarded_to")%></td>

<td><%=rs("tapal_type")%></td>
<!-- ACTION ICONS -->

<td>

<div class="action-icons">

<a href="edit_inward.asp?id=<%=rs("tapal_no")%>">

<span class="edit icon-btn">✏️</span>

</a>

<a href="inward.asp?delete=<%=rs("tapal_no")%>&page=<%=page%>&rows=<%=rows%>"
onclick="return confirm('Delete this tapal?')">

<span class="delete icon-btn" style="color:red; cursor:pointer;">
    🗑️
</span>

</a>

</div>

</td>

</tr>

<%

count = count - 1

rs.MoveNext
Loop

%>

</table>

</div>

<!-- PAGINATION -->

<div class="pagination-container">

<!-- ROWS -->

<form method="get" class="rows-box">

<span><b>Rows Per Page</b></span>

<input type="number"
name="rows"
value="<%=rows%>"
min="1">

<input type="hidden"
name="page"
value="1">

<button type="submit" class="apply-btn">

Apply

</button>

</form>

<!-- PAGE -->

<form method="get" class="page-box">

<a href="inward.asp?page=1&rows=<%=rows%>" class="page-btn">

<span>⏮</span>

</a>

<a href="inward.asp?page=<%=page-1%>&rows=<%=rows%>" class="page-btn">

<span>◀</span>

</a>

<span class="page-text">1</span>

<input type="number"
name="page"
value="<%=page%>"
min="1"
max="<%=totalPages%>">

<input type="hidden"
name="rows"
value="<%=rows%>">

<span class="page-text"><%=totalPages%></span>

<a href="inward.asp?page=<%=page+1%>&rows=<%=rows%>" class="page-btn">

<span>▶</span>

</a>

<a href="inward.asp?page=<%=totalPages%>&rows=<%=rows%>" class="page-btn">

<span>⏭</span>

</a>

</form>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>