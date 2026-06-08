
<%@ Language="VBScript" %>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<title>Settings</title>

<!--#include file="../includes/header.asp"-->

<style>

/* ================= DARK MODE ================= */

body.dark-mode{
background:#111827 !important;
color:#f3f4f6 !important;
}

body.dark-mode .settings-card{
background:#1f2937 !important;
color:#f3f4f6 !important;
}

body.dark-mode .settings-card h3{
color:#60a5fa !important;
}

body.dark-mode .page-title h2{
color:#f3f4f6 !important;
}

body.dark-mode .form-group label,
body.dark-mode .check-group label,
body.dark-mode .about-box,
body.dark-mode .info-table td{
color:#f3f4f6 !important;
}

body.dark-mode .form-group input,
body.dark-mode .form-group select{
background:#374151 !important;
color:white !important;
border:1px solid #4b5563 !important;
}

body.dark-mode .info-table td{
border-bottom:1px solid #374151 !important;
}

body.dark-mode .content{
background:#111827 !important;
}

/* ================= PAGE ================= */

.content{
padding:25px;
}

/* ================= TITLE ================= */

.page-title{
display:flex;
align-items:center;
justify-content:space-between;
margin-bottom:25px;
}

.page-title-left{
display:flex;
align-items:center;
gap:12px;
}

.page-title h2{
color:#001b68;
}

/* ================= SETTINGS GRID ================= */

.settings-grid{
display:grid;
grid-template-columns:1fr 1fr;
gap:20px;
}

/* ================= CARD ================= */

.settings-card{
background:white;
border-radius:18px;
padding:25px;
box-shadow:0 3px 10px rgba(0,0,0,0.08);
}

.settings-card h3{
margin-bottom:20px;
color:#ff5e00;
display:flex;
align-items:center;
gap:10px;
}

/* ================= FORM ================= */

.form-group{
margin-bottom:18px;
display:flex;
flex-direction:column;
}

.form-group label{
margin-bottom:8px;
font-weight:600;
color:#444;
}

.form-group input,
.form-group select{
padding:12px;
border:1px solid #ddd;
border-radius:10px;
font-size:14px;
outline:none;
}

.form-group input:focus,
.form-group select:focus{
border-color:#1265ff;
}

/* ================= CHECKBOX ================= */

.check-group{
display:flex;
align-items:center;
gap:10px;
margin-bottom:12px;
}

/* ================= BUTTON ================= */

.save-btn{
margin-top:15px;
background:linear-gradient(to right,#1265ff,#005eff);
color:white;
border:none;
padding:12px 22px;
border-radius:12px;
cursor:pointer;
font-size:15px;
font-weight:600;
display:flex;
align-items:center;
gap:10px;
}

.save-btn:hover{
opacity:0.9;
}

/* ================= INFO TABLE ================= */

.info-table{
width:100%;
border-collapse:collapse;
}

.info-table td{
padding:12px;
border-bottom:1px solid #eee;
}

/* ================= BACKUP BUTTONS ================= */

.action-btn{
background:#ff9800;
color:white;
border:none;
padding:12px 18px;
border-radius:10px;
cursor:pointer;
margin-right:10px;
margin-top:10px;
font-weight:600;
}

/* ================= ABOUT ================= */

.about-box{
line-height:2;
color:#444;
}

/* ================= THEME SWITCH ================= */

.switch{
position:relative;
display:inline-block;
width:60px;
height:30px;
}

.switch input{
opacity:0;
width:0;
height:0;
}

.slider{
position:absolute;
cursor:pointer;
top:0;
left:0;
right:0;
bottom:0;
background:#ccc;
transition:.4s;
border-radius:30px;
}

.slider:before{
position:absolute;
content:"";
height:24px;
width:24px;
left:3px;
bottom:3px;
background:white;
transition:.4s;
border-radius:50%;
}

input:checked + .slider{
background:#1265ff;
}

input:checked + .slider:before{
transform:translateX(30px);
}

/* ================= RESPONSIVE ================= */

@media(max-width:900px){

.settings-grid{
grid-template-columns:1fr;
}

.page-title{
flex-direction:column;
align-items:flex-start;
gap:20px;
}

}

</style>

</head>

<body>

<div class="content">

<!-- ================= TITLE ================= -->

<div class="page-title">

<div class="page-title-left">

<i class="fa-solid fa-gear"
style="font-size:28px;color:#1265ff;"></i>

<h2>System Settings</h2>

</div>

<!-- ================= COMPACT THEME TOGGLE ================= -->

<div class="settings-card" style="padding:20px;width:320px;">

<div style="
display:flex;
align-items:center;
justify-content:space-between;
">

<div style="display:flex;align-items:center;gap:12px;">

<div style="
width:48px;
height:48px;
border-radius:14px;
background:linear-gradient(to right,#1265ff,#7c3aed);
display:flex;
align-items:center;
justify-content:center;
color:white;
font-size:20px;
">

<i class="fa-solid fa-moon"></i>

</div>

<div>

<h3 style="
margin:0;
font-size:18px;
color:#1265ff;
">
Theme Mode
</h3>

<small style="color:#777;">
Dark / Light Appearance
</small>

</div>

</div>

<label class="switch">

<input type="checkbox" id="themeToggle">

<span class="slider"></span>

</label>

</div>

</div>

</div>

<!-- ================= SETTINGS GRID ================= -->

<div class="settings-grid">

<!-- ================= SYSTEM SETTINGS ================= -->

<div class="settings-card">

<h3>
<i class="fa-solid fa-sliders"></i>
System Settings
</h3>

<div class="form-group">
<label>System Name</label>
<input type="text" value="NLC Despatch Monitoring System">
</div>

<div class="form-group">
<label>Organization Name</label>
<input type="text" value="NLC India Limited">
</div>


<button class="save-btn">
<i class="fa-solid fa-floppy-disk"></i>
Save Settings
</button>

</div>



<!-- ================= SECURITY SETTINGS ================= -->

<div class="settings-card">

<h3>
<i class="fa-solid fa-lock"></i>
Security Settings
</h3>

<div class="form-group">
<label>Change Password</label>
<input type="password" placeholder="Enter new password">
</div>

<div class="form-group">
<label>Session Timeout</label>

<select>
<option>15 Minutes</option>
<option>30 Minutes</option>
<option>1 Hour</option>
</select>

</div>

<button class="save-btn">
<i class="fa-solid fa-key"></i>
Update Security
</button>

</div>

<!-- ================= DATABASE SETTINGS ================= -->

<div class="settings-card">

<h3>
<i class="fa-solid fa-database"></i>
Database Information
</h3>

<table class="info-table">

<tr>
<td><b>Database</b></td>
<td>testdb</td>
</tr>

<tr>
<td><b>Server</b></td>
<td>SQLExpress</td>
</tr>

<tr>
<td><b>Status</b></td>
<td style="color:green;font-weight:bold;">
Connected
</td>
</tr>

<tr>
<td><b>Technology</b></td>
<td>ASP Classic + SQL Server</td>
</tr>

</table>

</div>

<!-- ================= BACKUP SETTINGS ================= -->

<div class="settings-card">

<h3>
<i class="fa-solid fa-download"></i>
Backup & Export
</h3>

<button class="action-btn">
<i class="fa-solid fa-database"></i>
Backup Database
</button>

<button class="action-btn">
<i class="fa-solid fa-file-export"></i>
Export Reports
</button>

<button class="action-btn">
<i class="fa-solid fa-rotate"></i>
Restore Backup
</button>

</div>

<!-- ================= ABOUT SYSTEM ================= -->

<div class="settings-card">

<h3>
<i class="fa-solid fa-circle-info"></i>
About
</h3>

<div class="about-box">

<b>Project:</b> Dispatch Monitoring System<br>

<b>Organization:</b> NLC India Limited<br>

<b>Version:</b> 1.0<br>

<b>Frontend:</b> HTML, CSS, JavaScript<br>

<b>Backend:</b> ASP Classic<br>

<b>Database:</b> SQL Server<br>

<b>Developed By:</b> AEC STUDENTS

</div>

</div>

</div>

</div>

<!--#include file="../includes/footer.asp"-->

<script>

/* ================= DARK MODE ================= */

const themeToggle = document.getElementById("themeToggle");

/* LOAD SAVED THEME */

if(localStorage.getItem("theme") === "dark"){

document.body.classList.add("dark-mode");
themeToggle.checked = true;

}

/* TOGGLE THEME */

themeToggle.addEventListener("change", function(){

if(this.checked){

document.body.classList.add("dark-mode");
localStorage.setItem("theme","dark");

}else{

document.body.classList.remove("dark-mode");
localStorage.setItem("theme","light");

}

});

</script>

</body>
</html>

