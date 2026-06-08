
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

Dim action
Dim message

action = Trim(Request.Form("action"))
message = ""

' ================= SIGNUP PROCESS =================

If action = "signup" Then

    Dim su_name
    Dim su_empid
    Dim su_password
    Dim su_department

    su_name = Trim(Request.Form("signup_name"))
    su_empid = Trim(Request.Form("signup_empid"))
    su_password = Trim(Request.Form("signup_password"))
    su_department = Trim(Request.Form("signup_department"))

    If su_name = "" OR su_empid = "" OR su_password = "" OR su_department = "" Then

        message = "Please fill all signup details"

    Else

        Dim checkUser
        Dim sqlCheck

        sqlCheck = "SELECT * FROM users WHERE employee_id='" & su_empid & "'"

        Set checkUser = conn.Execute(sqlCheck)

        If Not checkUser.EOF Then

            message = "Employee ID already exists"

        Else

            Dim sqlInsert

            sqlInsert = "INSERT INTO users(username,employee_id,password_hash,department) " & _
                        "VALUES('" & su_name & "','" & su_empid & "','" & su_password & "','" & su_department & "')"

            conn.Execute sqlInsert

            message = "Signup Successfully! Please Login."

        End If

        checkUser.Close
        Set checkUser = Nothing

    End If

End If

' ================= LOGIN PROCESS =================

If action = "login" Then

    Dim empid
    Dim password
    Dim password_hash
    empid = Trim(Request.Form("employee_id"))
    password = Trim(Request.Form("password"))
    password_hash = password 
    If empid = "" OR password = "" Then

        message = "Please fill all details"

    Else

        Dim rs
        Dim sqlLogin

       sqlLogin = "SELECT * FROM users WHERE employee_id='" & empid & _
"' AND password_hash='" & password_hash & "'"

        Set rs = conn.Execute(sqlLogin)

        If rs.EOF Then

            message = "Username or Password not found"

        Else

            Session("EmployeeID") = empid
Session("UserName") = rs("username")
Session("Department") = rs("department")

Dim dept

dept = UCase(Trim(rs("department")))

If dept = "HR" Then

    Response.Redirect "hr.asp"

ElseIf dept = "ES-I" Then

    Response.Redirect "es1.asp"

ElseIf dept = "ES-II" Then

    Response.Redirect "es2.asp"

ElseIf dept = "ES-III" Then

    Response.Redirect "es3.asp"

ElseIf dept = "ETM" Then

    Response.Redirect "etm.asp"

ElseIf dept = "CS" Then

    Response.Redirect "cs.asp"

ElseIf dept = "ROADS" Then

    Response.Redirect "roads.asp"

ElseIf dept = "HORTICULTURE" Then

    Response.Redirect "horticulture.asp"

ElseIf dept = "CIVIL" Then

    Response.Redirect "civil.asp"

ElseIf dept = "WSD" Then

    Response.Redirect "wsd.asp"

ElseIf dept = "FINANCE" Then

    Response.Redirect "finance.asp"

Else

    Response.Redirect "index.asp"

End If

        End If

        rs.Close
        Set rs = Nothing

    End If

End If

%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">

<title>NLC Township Login</title>

<link rel="stylesheet"
href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">

<style>

/* ================= GOOGLE FONT ================= */

@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700;800&display=swap');

*{
    margin:0;
    padding:0;
    box-sizing:border-box;
    font-family:'Poppins',sans-serif;
}

body{
    width:100%;
    height:100vh;
    display:flex;
    align-items:center;
    justify-content:center;
    overflow:hidden;
}

/* ================= MAIN CONTAINER ================= */

.main-container{
    width:98%;
    height:96vh;
    background:rgb(233, 231, 231);
    border-radius:20px;
    overflow:hidden;
    display:flex;
    box-shadow:0 15px 40px rgba(0,0,0,0.25);
    transition:0.3s;
}

/* ================= LEFT SIDE ================= */

.left-side{
    width:78%;
    height:100%;
    border-radius:15px;
    position:relative;
    overflow:hidden;
}

.left-side img{
    width:100%;
    height:100%;
    object-fit:cover;
}

/* ================= LEFT OVERLAY ================= */

.left-overlay{
    position:absolute;
    inset:0;
    background:linear-gradient(
    rgba(0,35,120,0.10),
    rgba(0,35,120,0.20)
    );
}

/* ================= LEFT CONTENT ================= */

.left-content{
    position:absolute;
    top:70px;
    left:50%;
    transform:translateX(-50%);
    text-align:center;
    width:100%;
    z-index:100;
}

/* ================= RIGHT SIDE ================= */

.right-side{
    width:52%;
    background:#dad7d7;
    position:relative;
    display:flex;
    align-items:center;
    justify-content:center;
    padding:40px;
}

/* ================= LOGIN CARD ================= */

.login-card{
    width:95%;
    background:rgb(235, 233, 233);
    border-radius:22px;
    padding:38px 32px;
    box-shadow:0 10px 30px rgba(0,0,0,0.08);
    transform:scale(0.92);
}

/* ================= TITLE ================= */

.login-card h1{
    text-align:center;
    color:#002b8f;
    font-size:42px;
    font-weight:800;
    margin-bottom:6px;
}

.login-card h2{
    text-align:center;
    color:#111;
    font-size:22px;
    font-weight:500;
    margin-bottom:28px;
}

/* ================= USER ICON ================= */

.user-icon-section{
    display:flex;
    align-items:center;
    justify-content:center;
    gap:16px;
    margin-bottom:22px;
}

.line{
    width:70px;
    height:1px;
    background:#d8d8d8;
}

.user-icon{
    width:58px;
    height:58px;
    border-radius:50%;
    background:#eef4ff;
    display:flex;
    align-items:center;
    justify-content:center;
    color:#002b8f;
    font-size:26px;
}

/* ================= WELCOME ================= */

.welcome-text{
    text-align:center;
    color:#666;
    font-size:16px;
    margin-bottom:22px;
}

/* ================= MESSAGE ================= */

.message-box{
    width:100%;
    padding:14px;
    border-radius:10px;
    background:#fff3cd;
    color:#856404;
    margin-bottom:18px;
    text-align:center;
    font-size:15px;
    font-weight:600;
}

/* ================= INPUT BOX ================= */

.input-box{
    width:100%;
    height:58px;
    border:1px solid #d8d8d8;
    border-radius:10px;
    margin-bottom:18px;
    display:flex;
    align-items:center;
    padding:0 18px;
    background:white;
}

.input-box i{
    font-size:18px;
    color:#666;
    width:32px;
}

.input-box input,
.input-box select{
    width:100%;
    border:none;
    outline:none;
    font-size:18px;
    background:transparent;
    color:#222;
}

/* ================= LOGIN BUTTON ================= */

.login-btn{
    width:100%;
    height:58px;
    border:none;
    border-radius:10px;
    background:#1565ff;
    color:white;
    font-size:24px;
    font-weight:600;
    cursor:pointer;
    margin-top:6px;
    transition:0.3s;
}

.login-btn:hover{
    background:#0047d4;
}

/* ================= OR SECTION ================= */

.or-section{
    display:flex;
    align-items:center;
    gap:16px;
    margin:24px 0;
}

.or-section .line{
    width:100%;
}

.or-section span{
    color:#666;
    font-size:16px;
}

/* ================= SIGNUP BUTTON ================= */

.sso-btn{
    width:100%;
    height:58px;
    border:1px solid #d8d8d8;
    border-radius:10px;
    background:white;
    font-size:18px;
    color:#111;
    font-weight:500;
    cursor:pointer;
    transition:0.3s;
}

.sso-btn:hover{
    background:#f4f7ff;
}

/* ================= FORGOT PASSWORD ================= */

.forgot{
    text-align:center;
    margin-top:24px;
}

.forgot a{
    text-decoration:none;
    color:#1565ff;
    font-size:18px;
    font-weight:500;
}

/* ================= POPUP ================= */

.popup-overlay{
    position:fixed;
    inset:0;
    background:rgba(0,0,0,0.45);
    display:none;
    align-items:center;
    justify-content:center;
    z-index:999;
}

.popup-box{
    width:460px;
    background:white;
    border-radius:20px;
    padding:35px;
    box-shadow:0 15px 40px rgba(0,0,0,0.25);
    position:relative;
}

.popup-box h2{
    text-align:center;
    color:#002b8f;
    margin-bottom:25px;
    font-size:32px;
}

.popup-close{
    position:absolute;
    right:22px;
    top:15px;
    font-size:30px;
    color:#666;
    cursor:pointer;
}

.back-btn{
    width:100%;
    height:58px;
    border:none;
    border-radius:10px;
    background:#666;
    color:white;
    font-size:20px;
    font-weight:600;
    cursor:pointer;
    margin-top:14px;
}

.back-btn:hover{
    background:#444;
}

/* ================= RESPONSIVE ================= */

@media(max-width:992px){

.main-container{
    flex-direction:column;
    height:auto;
}

.left-side{
    width:100%;
    height:400px;
}

.right-side{
    width:100%;
}

}

</style>

</head>

<body>

<!-- ================= MAIN CONTAINER ================= -->

<div class="main-container" id="mainContainer">

<!-- ================= LEFT SIDE ================= -->

<div class="left-side">

<img src="../assets/images/NLC.png">

<div class="left-overlay"></div>

<div class="left-content"></div>

</div>

<!-- ================= RIGHT SIDE ================= -->

<div class="right-side">

<!-- ================= LOGIN CARD ================= -->

<div class="login-card">

<h1>NLC TOWNSHIP</h1>

<h2>Despatch & File Tracking System</h2>

<div class="user-icon-section">

<div class="line"></div>

<div class="user-icon">
<i class="fa-regular fa-user"></i>
</div>

<div class="line"></div>

</div>

<div class="welcome-text">
Welcome! Please login to your account
</div>

<% If message <> "" Then %>

<div class="message-box">
<%=message%>
</div>

<% End If %>

<!-- ================= LOGIN FORM ================= -->

<form method="post">

<input type="hidden" name="action" value="login">

<div class="input-box">

<i class="fa-regular fa-user"></i>

<input type="text"
name="employee_id"
placeholder="Enter Employee ID">

</div>

<div class="input-box">

<i class="fa-solid fa-lock"></i>

<input type="password"
id="password"
name="password"
placeholder="Enter Password">

<i class="fa-regular fa-eye" id="togglePassword"></i>

</div>

<button type="submit" class="login-btn">

<i class="fa-solid fa-arrow-right-to-bracket"></i>

&nbsp; Login

</button>

</form>

<!-- ================= OR SECTION ================= -->

<div class="or-section">

<div class="line"></div>

<span>OR</span>

<div class="line"></div>

</div>

<!-- ================= SIGNUP BUTTON ================= -->

<button class="sso-btn" onclick="openPopup()">

<i class="fa-solid fa-shield-halved"></i>

&nbsp;&nbsp;Don't have an account? <b>Sign Up</b>

</button>

<!-- ================= FORGOT PASSWORD ================= -->

<div class="forgot">

<a href="#">
Forgot Password?
</a>

</div>

</div>

</div>

</div>

<!-- ================= SIGNUP POPUP ================= -->

<div class="popup-overlay" id="popupOverlay">

<div class="popup-box">

<div class="popup-close" onclick="closePopup()">
&times;
</div>

<h2>Create Account</h2>

<form method="post">

<input type="hidden" name="action" value="signup">

<!-- USERNAME -->

<div class="input-box">

<i class="fa-regular fa-user"></i>

<input type="text"
name="signup_name"
placeholder="Enter Username">

</div>

<!-- EMPLOYEE ID -->

<div class="input-box">

<i class="fa-solid fa-id-card"></i>

<input type="text"
name="signup_empid"
placeholder="Enter Employee ID">

</div>

<!-- DEPARTMENT -->

<div class="input-box">

<i class="fa-solid fa-building"></i>

<select name="signup_department">

<option value="">Select Department</option>

<option value="ETM">ETM</option>
<option value="ES-I">ES-I</option>
<option value="ES-II">ES-II</option>
<option value="ES-III">ES-III</option>
<option value="CS">CS</option>
<option value="HR">HR</option>
<option value="ROADS">ROADS</option>
<option value="HORTICULTURE">HORTICULTURE</option>
<option value="CIVIL">CIVIL</option>
<option value="WSD">WSD</option>
<option value="FINANCE">FINANCE</option>

</select>

</div>

<!-- PASSWORD -->

<div class="input-box">

<i class="fa-solid fa-lock"></i>

<input type="password"
name="signup_password"
placeholder="Enter Password">

</div>

<!-- SIGNUP BUTTON -->

<button type="submit" class="login-btn">

Sign Up

</button>

<!-- BACK BUTTON -->

<button type="button"
class="back-btn"
onclick="closePopup()">

Back

</button>

</form>

</div>

</div>

<script>

function openPopup(){

document.getElementById("popupOverlay").style.display="flex";

document.getElementById("mainContainer").style.filter="blur(5px)";

}

function closePopup(){

document.getElementById("popupOverlay").style.display="none";

document.getElementById("mainContainer").style.filter="blur(0px)";

}
const password = document.getElementById("password");
const toggle = document.getElementById("togglePassword");

toggle.addEventListener("click", function () {

    // if password hidden → show
    if (password.type === "password") {
        password.type = "text";
        toggle.classList.remove("fa-eye");
        toggle.classList.add("fa-eye-slash");
    }
    // if password visible → hide
    else {
        password.type = "password";
        toggle.classList.remove("fa-eye-slash");
        toggle.classList.add("fa-eye");
    }

});
</script>

<%
conn.Close
Set conn = Nothing
%>

</body>

</html>

