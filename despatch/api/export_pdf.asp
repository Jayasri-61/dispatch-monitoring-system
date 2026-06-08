<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Response.ContentType = "application/msword"
Response.AddHeader "Content-Disposition","attachment;filename=Tapal_Report.doc"

Dim moduleType
Dim fromDate
Dim toDate
Dim tapalType
Dim division
Dim sql
Dim rs

moduleType = Request("module_type")
fromDate = Request("from_date")
toDate = Request("to_date")
tapalType = Request("tapal_type")
division = Request("division")

If moduleType = "Inward" Then

    sql = "SELECT * FROM inward_tapal WHERE status_flag <> 'D' "

    If fromDate <> "" Then
        sql = sql & " AND receive_dt >= '" & fromDate & "'"
    End If

    If toDate <> "" Then
        sql = sql & " AND receive_dt <= '" & toDate & "'"
    End If

    If tapalType <> "" Then
        sql = sql & " AND tapal_type='" & tapalType & "'"
    End If

    If division <> "" Then
        sql = sql & " AND division LIKE '%" & division & "%'"
    End If

    sql = sql & " ORDER BY receive_dt DESC"

Else

    sql = "SELECT * FROM outward_tapal WHERE status_flag <> 'D' "

    If fromDate <> "" Then
        sql = sql & " AND sent_date >= '" & fromDate & "'"
    End If

    If toDate <> "" Then
        sql = sql & " AND sent_date <= '" & toDate & "'"
    End If

    If tapalType <> "" Then
        sql = sql & " AND tapal_type='" & tapalType & "'"
    End If

    If division <> "" Then
        sql = sql & " AND division LIKE '%" & division & "%'"
    End If

    sql = sql & " ORDER BY sent_date DESC"

End If

Set rs = conn.Execute(sql)

%>

<h2>Tapal Report</h2>

<table border="1" cellpadding="8" cellspacing="0">

<tr>

<%

Dim i

For i = 0 To rs.Fields.Count - 1

%>

<th><%=rs.Fields(i).Name%></th>

<%
Next
%>

</tr>

<%

Do Until rs.EOF

%>

<tr>

<%

For i = 0 To rs.Fields.Count - 1

%>

<td><%=rs.Fields(i).Value%></td>

<%
Next
%>

</tr>

<%

rs.MoveNext
Loop

%>

</table>