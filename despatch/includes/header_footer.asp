

<%
Dim currentPage
currentPage = LCase(Request.ServerVariables("SCRIPT_NAME"))
%>
<!DOCTYPE html>
<html>

<head>

<meta charset="UTF-8">

<title>NLC DESPATCH SYSTEM</title>

<meta name="viewport"
content="width=device-width, initial-scale=1.0">

<style>

*{
margin:0;
padding:0;
box-sizing:border-box;
font-family:'Segoe UI',sans-serif;
}

body{
background:#eef3f9;
overflow-x:hidden;
display:flex;
flex-direction:column;
min-height:100vh;
}

/* ================= HEADER ================= */

.main-header{
width:100%;
background:linear-gradient(135deg,#001b68,#00308f);
padding:16px 35px;
display:flex;
align-items:center;
justify-content:space-between;
box-shadow:0 4px 15px rgba(0,0,0,0.15);
position:sticky;
top:0;
z-index:999;
}

/* ================= LEFT ================= */

.header-left{
display:flex;
align-items:center;
gap:18px;
}

.header-left img{
width:68px;
height:68px;
border-radius:50%;
background:white;
padding:5px;
object-fit:contain;
}

/* ================= TITLE ================= */

.header-title h1{
font-size:28px;
font-weight:800;
color:white;
letter-spacing:1px;
margin-bottom:4px;
}

.header-title p{
font-size:14px;
color:#dbeafe;
font-weight:500;
letter-spacing:0.5px;
}

/* ================= RIGHT ================= */

.header-right{
display:flex;
align-items:center;
gap:14px;
background:rgba(255,255,255,0.12);
padding:10px 18px;
border-radius:16px;
backdrop-filter:blur(6px);
border:1px solid rgba(255,255,255,0.15);
}

/* USER ICON */

.header-right svg{
width:34px;
height:34px;
fill:white;
}

.header-user small{
display:block;
font-size:12px;
color:#dbeafe;
margin-bottom:2px;
}

.header-user h3{
font-size:15px;
font-weight:700;
color:white;
}

/* ================= PAGE CONTENT ================= */

.page-content{
flex:1;
padding:25px;
}


/* ================= RESPONSIVE ================= */

@media(max-width:768px){

.main-header{
flex-direction:column;
gap:18px;
text-align:center;
padding:20px;
}

.header-left{
flex-direction:column;
}

.header-title h1{
font-size:22px;
}

.header-right{
width:100%;
justify-content:center;
}

}

</style>

</head>

<body>

<!-- ================= HEADER ================= -->

<div class="main-header">

<!-- LEFT -->

<div class="header-left">

<img src="../assets/images/image3.jpeg">

<div class="header-title">

<h1>NLC INDIA LIMITED</h1>

<p>DESPATCH MONITORING SYSTEM</p>

</div>

</div>

<!-- RIGHT -->

<div class="header-right">

<!-- USER SVG ICON -->

<svg xmlns="http://www.w3.org/2000/svg"
viewBox="0 0 16 16">

<path d="M8 8a3 3 0 1 0 0-6 3 3 0 0 0 0 6zm2 
1a4 4 0 0 1 4 4v1H2v-1a4 4 0 0 1 4-4h4z"/>

</svg>

<div class="header-user">

<small>Welcome</small>

<h3>
<%=Session("UserName")%>
</h3>

</div>

</div>

</div>

</body>
</html>
