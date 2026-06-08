<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

On Error Resume Next

Dim action_type
Dim tapal_no
Dim forward_division
Dim current_division
Dim sql
Dim rs

action_type      = Trim(Request.Form("action_type"))
tapal_no         = Trim(Request.Form("tapal_no"))
forward_division = Trim(Request.Form("forward_division"))

' ================= GET CURRENT DIVISION =================

current_division = ""

Set rs = conn.Execute( _
"SELECT current_division FROM outward_tapal " & _
"WHERE tapal_no='" & Replace(tapal_no,"'","''") & "'")

If Not rs.EOF Then

    current_division = rs("current_division")

End If
Dim redirectPage

Select Case UCase(current_division)

    Case "ES-I"
        redirectPage = "es1.asp"

    Case "ES-II"
        redirectPage = "es2.asp"

    Case "ES-III"
        redirectPage = "es3.asp"

    Case "CIVIL"
        redirectPage = "civil.asp"

    Case "CS"
        redirectPage = "cs.asp"

    Case "ETM"
        redirectPage = "etm.asp"

    Case "FINANCE"
        redirectPage = "finance.asp"

    Case "HORTICULTURE"
        redirectPage = "horticulture.asp"

    Case "HR"
        redirectPage = "hr.asp"

    Case "ROADS"
        redirectPage = "roads.asp"

    Case "WSD"
        redirectPage = "wsd.asp"

    Case Else
        redirectPage = "outward.asp"

End Select

' =========================================================
' ====================== READ ACTION ======================
' =========================================================

If action_type = "READ" Then

    sql = "UPDATE outward_tapal SET " & _
          "accepted_status='READ', " & _
          "tapal_status='READ' " & _
          "WHERE tapal_no='" & Replace(tapal_no,"'","''") & "'"

    conn.Execute sql

    sql = "UPDATE tapal_movement SET " & _
          "remarks='Tapal Read By " & current_division & "', " & _
          "status='READ' " & _
          "WHERE tapal_id='" & Replace(tapal_no,"'","''") & "' " & _
          "AND to_person='" & Replace(current_division,"'","''") & "' " & _
          "AND status='PENDING'"

    conn.Execute sql

    Response.Redirect(redirectPage & "?status=READ")

End If

' =========================================================
' ====================== HOLD ACTION ======================
' =========================================================

If action_type = "HOLD" Then

    sql = "UPDATE outward_tapal SET " & _
          "tapal_status='HOLD' " & _
          "WHERE tapal_no='" & Replace(tapal_no,"'","''") & "'"

    conn.Execute sql

    sql = "UPDATE tapal_movement SET " & _
          "remarks='Tapal On Hold In " & current_division & "', " & _
          "status='HOLD' " & _
          "WHERE tapal_id='" & Replace(tapal_no,"'","''") & "' " & _
          "AND to_person='" & Replace(current_division,"'","''") & "'"

    conn.Execute sql

   Response.Redirect(redirectPage & "?status=HOLD")

End If

' =========================================================
' ====================== EDIT ACTION ======================
' =========================================================

If action_type = "EDIT" Then

    sql = "UPDATE outward_tapal SET " & _
          "tapal_status='READ' " & _
          "WHERE tapal_no='" & Replace(tapal_no,"'","''") & "'"

    conn.Execute sql

    sql = "UPDATE tapal_movement SET " & _
          "remarks='Hold Removed By " & current_division & "', " & _
          "status='READ' " & _
          "WHERE tapal_id='" & Replace(tapal_no,"'","''") & "' " & _
          "AND to_person='" & Replace(current_division,"'","''") & "'"

    conn.Execute sql

    Response.Redirect(redirectPage & "?status=READ")

End If

' =========================================================
' ==================== FORWARD ACTION =====================
' =========================================================

If action_type = "FORWARD" Then

    sql = "UPDATE outward_tapal SET " & _
          "previous_division = current_division, " & _
          "current_division = '" & Replace(forward_division,"'","''") & "', " & _
          "pending_division = '" & Replace(forward_division,"'","''") & "', " & _
          "accepted_status = 'PENDING', " & _
          "tapal_status = 'WAITING' " & _
          "WHERE tapal_no = '" & Replace(tapal_no,"'","''") & "'"

    conn.Execute sql

    sql = "INSERT INTO tapal_movement " & _
          "(tapal_id, tapal_type, from_person, to_person, move_date, move_dttime, remarks, status) VALUES (" & _
          "'" & Replace(tapal_no,"'","''") & "'," & _
          "'OUTWARD'," & _
          "'" & Replace(current_division,"'","''") & "'," & _
          "'" & Replace(forward_division,"'","''") & "'," & _
          "'" & Date() & "'," & _
          "'" & Now() & "'," & _
          "'Waiting For Acceptance'," & _
          "'PENDING')"

    conn.Execute sql

    Response.Redirect(redirectPage & "?status=FORWARDED")

End If

' =========================================================
' ======================= ERROR ===========================
' =========================================================

If Err.Number <> 0 Then

    Response.Write "<h2 style='color:red'>ERROR : " & Err.Description & "</h2>"
    Response.End

End If

Response.Redirect(Request.ServerVariables("HTTP_REFERER"))

%>