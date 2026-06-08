<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

' ================= SOFT DELETE =================

If Request.QueryString("delete") <> "" Then

    conn.Execute "UPDATE outward_tapal SET status_flag='D' WHERE tapal_no='" & Request.QueryString("delete") & "'"

    Response.Redirect("outward.asp")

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

Set rsCount = conn.Execute("SELECT COUNT(*) AS total FROM outward_tapal WHERE status_flag <> 'D'")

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

query = "SELECT TOP " & rows & " * FROM outward_tapal WHERE tapal_no NOT IN (" & _
        "SELECT TOP " & startRecord & " tapal_no FROM outward_tapal WHERE status_flag <> 'D' ORDER BY tapal_no DESC" & _
        ") AND status_flag <> 'D' ORDER BY tapal_no DESC"

Set rs = conn.Execute(query)

count = totalRecords - startRecord

%>

<!DOCTYPE html>
<html>

<head>

<title>Outward Tapals</title>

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
font-weight:600;
display:flex;
align-items:center;
gap:10px;
transition:0.3s;
}

.add-btn:hover{
transform:translateY(-2px);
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
min-width:1200px;
}

table th{
background:#f4f6fb;
padding:15px;
text-align:left;
white-space:nowrap;
font-weight:700;
}

table td{
padding:15px;
border-bottom:1px solid #eee;
white-space:nowrap;
font-size:15px;
}

/* ACTION ICONS */

.action-icons{
display:flex;
gap:15px;
}

.edit{color:#16a34a;}
.delete{color:#ff2d2d;}

.icon-btn{
font-size:18px;
cursor:pointer;
}

/* EMPTY */

.empty{
text-align:center;
padding:20px;
color:#777;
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
✈️
Outward Tapals
</h2>

<button class="add-btn"
onclick="window.location.href='add_outward.asp'">

➕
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
<th>Sender Name(CPF No)</th>
<th>Sender Division</th>
<th>Subject</th>
<th>Address</th>
<th>Despatch No</th>
<th>Tapal mode</th>
<th>Receiver</th>
<th>Receiver Division</th>
<th>stamp value</th>
<th>EMS Postal No</th>
<th>Tapal Type</th>
<th>Zone No</th>
<th>Action</th>
</tr>

<%

If Not rs.EOF Then

Do Until rs.EOF

%>

<tr>

<td><%=count%></td>

<td>
<%=Day(rs("sent_date")) & "-" & Right("0" & Month(rs("sent_date")),2) & "-" & Year(rs("sent_date"))%>
</td>

<td><%=rs("tapal_no")%></td>

<td><%=rs("sent_by")%></td>

<td><%=rs("division")%></td>

<td><%=rs("subject")%></td>

<td><%=rs("address")%></td>

<td><%=rs("dispatch_no")%></td>

<td><%=rs("tap_mode")%></td>

<td><%=rs("receiver")%></td>

<td><%=rs("division_sending")%></td>

<td><%=rs("stamp_value")%></td>

<td><%=rs("ems_postal_no")%></td>

<td><%=rs("tapal_type")%></td>

<td><%=rs("zone_no")%></td>

<td>

<div class="action-icons">

<a href="edit_outward.asp?id=<%=rs("tapal_no")%>">
<span class="edit icon-btn">✏️</span>
</a>

<a href="outward.asp?delete=<%=rs("tapal_no")%>&page=<%=page%>&rows=<%=rows%>"
onclick="return confirm('Delete this tapal?')">

<span class="delete icon-btn">🗑️</span>

</a>

</div>

</td>

</tr>

<%

count = count - 1

rs.MoveNext
Loop

Else

%>

<tr>
<td colspan="16" class="empty">No records found</td>
</tr>

<%

End If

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

<a href="outward.asp?page=1&rows=<%=rows%>" class="page-btn">
⏮
</a>

<a href="outward.asp?page=<%=page-1%>&rows=<%=rows%>" class="page-btn">
◀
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

<a href="outward.asp?page=<%=page+1%>&rows=<%=rows%>" class="page-btn">
▶
</a>

<a href="outward.asp?page=<%=totalPages%>&rows=<%=rows%>" class="page-btn">
⏭
</a>

</form>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

</body>
</html>