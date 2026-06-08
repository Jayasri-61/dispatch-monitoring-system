<%@ Language="VBScript" %>

<%

Session.Abandon

Response.Redirect("login.asp?msg=logout")

%>