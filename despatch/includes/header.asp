<%
Dim currentPage
currentPage = LCase(Request.ServerVariables("SCRIPT_NAME"))
%>
<meta charset="UTF-8">


<style>
    
/* ================= ZOOM FIX ================= */

html{
    zoom:80%;
}

@-moz-document url-prefix() {
    body{
        transform:scale(0.8);
        transform-origin:top left;
        width:125%;
    }
}

/* ================= BODY ================= */

body{
    margin:0;
    padding:0;
    font-family:Arial, sans-serif;
    background:#f1f5f9;
}

*{
    margin:0;
    padding:0;
    box-sizing:border-box;
    font-family:'Segoe UI',sans-serif;
}

body{
    background:#f4f6fb;
    overflow-x:hidden;
}

/* ================= DARK MODE ================= */

body.dark-mode{
    background:#0f172a !important;
    color:#f1f5f9 !important;
}

body.dark-mode .main{
    background:#0f172a !important;
}

body.dark-mode .sidebar{
    background:linear-gradient(to bottom,#020617,#111827) !important;
}

body.dark-mode .menu li a{
    color:#f1f5f9 !important;
}

body.dark-mode .menu li a:hover,
body.dark-mode .menu li a.active{
    background:#2563eb !important;
}

body.dark-mode .topbar{
    background:#111827 !important;
    color:white !important;
}

body.dark-mode .search-box input{
    background:#1e293b !important;
    color:white !important;
}

body.dark-mode .search-box input::placeholder{
    color:#cbd5e1 !important;
}

body.dark-mode .search-box span{
    color:#cbd5e1 !important;
}

body.dark-mode .user-profile{
    color:white !important;
}

body.dark-mode .settings-card,
body.dark-mode .table-box,
body.dark-mode .search-card,
body.dark-mode .report-box,
body.dark-mode .form-container,
body.dark-mode .dashboard-card,
body.dark-mode .content-box{
    background:#1e293b !important;
    color:white !important;
}

body.dark-mode table th{
    background:#111827 !important;
    color:white !important;
}

body.dark-mode table td{
    background:#1e293b !important;
    color:#f1f5f9 !important;
    border-color:#334155 !important;
}

body.dark-mode input,
body.dark-mode textarea,
body.dark-mode select{
    background:#0f172a !important;
    color:white !important;
    border:1px solid #334155 !important;
}

body.dark-mode label,
body.dark-mode h1,
body.dark-mode h2,
body.dark-mode h3,
body.dark-mode h4,
body.dark-mode h5,
body.dark-mode p,
body.dark-mode span,
body.dark-mode td,
body.dark-mode th,
body.dark-mode small,
body.dark-mode div{
    color:#f1f5f9 !important;
}

body.dark-mode .footer{
    background:#111827 !important;
    color:white !important;
}

body.dark-mode .notification-dropdown{
    background:#1e293b !important;
    color:white !important;
}

body.dark-mode a{
    color:#93c5fd !important;
}

/* ================= SEARCH RESULT POPUP ================= */

.search-result-box{
    position:absolute;
    top:65px;
    left:0;
    width:100%;
    background:white;
    border-radius:14px;
    box-shadow:0 6px 20px rgba(0,0,0,0.15);
    z-index:9999;
    display:none;
    overflow:hidden;
}

body.dark-mode .search-result-box{
    background:#1e293b !important;
    border:1px solid #334155;
}

.search-result-header{
    display:flex;
    align-items:center;
    justify-content:space-between;
    padding:14px 16px;
    background:#1265ff;
    color:white;
}

.search-result-header h4{
    font-size:15px;
}

.close-search{
    cursor:pointer;
    font-size:18px;
}

.search-result-content{
    padding:15px;
    max-height:350px;
    overflow:auto;
}

.result-item{
    padding:12px;
    border-bottom:1px solid #eee;
    line-height:1.8;
    font-size:14px;
}

body.dark-mode .result-item{
    border-bottom:1px solid #334155;
}

.no-result{
    padding:25px;
    text-align:center;
    font-weight:600;
    color:#ef4444;
}

.container{
    display:flex;
}

/* ================= SIDEBAR ================= */

.sidebar{
    width:270px;
    height:127vh;
    background:linear-gradient(to bottom,#001b68,#001247);
    color:white;
    position:fixed;
    left:0;
    top:0;
    display:flex;
    flex-direction:column;
    justify-content:space-between;
    transition:0.3s;
    z-index:1000;
    overflow:hidden;
}

.sidebar.hide{
    left:-250px;
}

.sidebar-top{
    padding:22px 18px;
}

.logo{
    display:flex;
    align-items:center;
    gap:14px;
    margin-bottom:35px;
}

.logo img{
    width:70px;
    height:70px;
    border-radius:50%;
    background:white;
    padding:4px;
}

.logo h2{
    font-size:17px;
}

.logo small{
    font-size:11px;
}

.menu{
    list-style:none;
}

.menu li{
    margin-bottom:12px;
}

.menu li a{
    display:flex;
    align-items:center;
    gap:15px;
    text-decoration:none;
    color:white;
    padding:15px 18px;
    border-radius:14px;
    font-size:16px;
    transition:0.3s;
}

.menu li a:hover,
.menu li a.active{
    background:#0f5fff;
}

.menu li a span{
    width:24px;
    font-size:20px;
}

/* ICON COLORS */

.dashboard-icon{color:#4da3ff;}
.inward-icon{color:#2dd36f;}
.outward-icon{color:#ff9f43;}
.track-icon{color:#bb6cff;}
.report-icon{color:#ffd43b;}
.user-icon{color:#63e6be;}
.setting-icon{color:#ced4da;}
.logout-icon{color:#ff6b6b;}

/* ================= SIDEBAR IMAGE FOOTER ================= */

.sidebar-footer{
    position:absolute;
    bottom:0;
    left:0;
    width:100%;
}

.sidebar-footer img{
    width:100%;
    height:220px;
    object-fit:cover;
    display:block;
}

.footer-content{
    position:absolute;
    bottom:15px;
    left:18px;
    color:white;
}

.footer-content h3{
    font-size:18px;
    margin-bottom:8px;
    font-weight:600;
}

.footer-content p{
    font-size:14px;
    display:flex;
    align-items:center;
    gap:8px;
}

/* ================= MAIN ================= */

.main{
    margin-left:250px;
    width:calc(100% - 250px);
    min-height:100vh;
    display:flex;
    flex-direction:column;
    transition:0.3s;
}

.main.full{
    margin-left:0;
    width:100%;
}

.main-content{
    flex:1;
}

/* ================= TOPBAR ================= */

.topbar{
    background:#001b68;
    color:white;
    padding:18px 30px;
    display:flex;
    align-items:center;
    justify-content:space-between;
}

.title{
    display:flex;
    align-items:center;
    gap:20px;
}

.menu-toggle{
    font-size:28px;
    cursor:pointer;
}

.search-box{
    width:420px;
    position:relative;
}

.search-box input{
    width:100%;
    padding:15px 45px 15px 18px;
    border:none;
    border-radius:10px;
}

.user-area{
    display:flex;
    align-items:center;
    gap:25px;
}

.user-profile{
    display:flex;
    align-items:center;
    gap:10px;
    text-decoration:none;
    color:white;
}

.user-profile img{
    width:45px;
    height:45px;
    border-radius:50%;
}

/* ================= FOOTER ================= */

.footer{
    background:#001b68;
    color:white;
    padding:18px;
    text-align:center;
    margin-top:auto;
}

</style>

<script>

window.onload = function () {

    var theme = localStorage.getItem("theme");

    if(theme === "dark"){

        document.body.classList.add("dark-mode");

    }

};

</script>

<div class="container">

<!-- SIDEBAR -->

<div class="sidebar" id="sidebar">

<div class="sidebar-top">

<div class="logo">

<img src="../assets/images/image3.jpeg">

<div>
<h2>NLC INDIA</h2>
<h2>LIMITED</h2>
</div>

</div>

<ul class="menu">

<li>
<a href="index.asp"
class="<% If InStr(currentPage,"index.asp")>0 Then Response.Write("active") End If %>">

<span class="dashboard-icon">🏠</span>
Dashboard

</a>
</li>

<li>
<a href="inward.asp"
class="<% If InStr(currentPage,"inward.asp")>0 Then Response.Write("active") End If %>">

<span class="inward-icon">📥</span>
Inward Tapals

</a>
</li>

<li>
<a href="outward.asp"
class="<% If InStr(currentPage,"outward.asp")>0 Then Response.Write("active") End If %>">

<span class="outward-icon">📤</span>
Outward Tapals

</a>
</li>

<li>
<a href="tracking.asp"
class='<% If InStr(currentPage, "tracking.asp") > 0 Then Response.Write("active") End If %>'>

<span class="track-icon">📍</span>
Tracking

</a>
</li>

<li>
<a href="reports.asp"
class="<% If InStr(currentPage,"reports.asp")>0 Then Response.Write("active") End If %>">

<span class="report-icon">📊</span>
Reports

</a>
</li>

<li>
<a href="users.asp"
class="<% If InStr(currentPage,"users.asp")>0 Then Response.Write("active") End If %>">

<span class="user-icon">👥</span>
Users

</a>
</li>

<li>
<a href="settings.asp"
class="<% If InStr(currentPage,"settings.asp")>0 Then Response.Write("active") End If %>">

<span class="setting-icon">⚙️</span>
Settings

</a>
</li>

<li>
<a href="logout.asp" onclick="return confirmLogout();">

<span class="logout-icon">🚪</span>
Logout

</a>
</li>

</ul>

</div>

<div class="sidebar-footer">

<img src="../assets/images/image.png">

<div class="footer-content">

<p>
<span style="color:#ff4d4d;">📍</span>
Neyveli
</p>

</div>

</div>

</div>

<!-- MAIN -->

<div class="main" id="main">

<div class="topbar">

<div class="title">

<span class="menu-toggle"
onclick="toggleSidebar()">

☰

</span>

<div>
<h1>DESPATCH MONITORING SYSTEM</h1>
<h3>TOWNSHIP ADMINISTRATION</h3>
</div>

</div>

<div class="search-box">

<input type="text"
id="globalSearch"
placeholder="Search tapal number...">

<span onclick="searchTapal()"
style="position:absolute;right:15px;top:16px;color:#666;cursor:pointer;">

🔍

</span>

<!-- SEARCH RESULT -->

<div class="search-result-box" id="searchResultBox">

<div class="search-result-header">

<h4>Tapal Details</h4>

<span class="close-search"
onclick="closeSearchBox()"
style="cursor:pointer;font-size:18px;">

❌

</span>

</div>

<div class="search-result-content" id="searchResultContent">

</div>

</div>

</div>

<div class="user-area">

<a href="#"
class="user-profile">

<img src="https://cdn-icons-png.flaticon.com/512/3135/3135715.png">

<div>

<small>Welcome</small>

<h3>
<%=Session("UserName")%>
</h3>

</div>

</a>

</div>

</div>

<div class="main-content">

<script>

function confirmLogout() {
    return confirm("Are you sure you want to logout?");
}

function toggleSidebar(){

document.getElementById("sidebar").classList.toggle("hide");

document.getElementById("main").classList.toggle("full");

}

function searchTapal(){

let tapalNo = document.getElementById("globalSearch").value.trim();

let resultBox = document.getElementById("searchResultBox");

let resultContent = document.getElementById("searchResultContent");

if(tapalNo === ""){

resultBox.style.display = "block";

resultContent.innerHTML = `
<div class="no-result">
Please enter tapal number
</div>
`;

return;

}

if(tapalNo === "1001"){

resultContent.innerHTML = `

<div class="result-item">
<b>Tapal No :</b> 1001<br>
<b>Module :</b> Inward<br>
<b>Sender :</b> Chennai Office<br>
<b>Subject :</b> Project Approval<br>
<b>Date :</b> 12-05-2026<br>
<b>Division :</b> HR Department<br>
<b>Status :</b> Active
</div>

`;

}else{

resultContent.innerHTML = `

<div class="no-result">
No Tapal Records Found
</div>

`;

}

resultBox.style.display = "block";

}

function closeSearchBox(){

document.getElementById("searchResultBox").style.display = "none";

}

document.getElementById("globalSearch").addEventListener("keypress", function(event){

if(event.key === "Enter"){

event.preventDefault();

searchTapal();

}

});

</script>