
<%@ Language="VBScript" %>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">

<title>NLC Dispatch Monitoring System</title>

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

html{
    scroll-behavior:smooth;
}

body{
    background:#eef3ff;
    overflow-x:hidden;
}

/* ================= HERO SECTION ================= */

.hero-section{
    position:relative;
    width:100%;
    min-height:950px;

    background:
    linear-gradient(
    rgba(0,0,0,0.45),
    rgba(0,0,0,0.45)
    ),

    url("../assets/images/home.png");

    background-size:cover;
    background-position:center;
    background-repeat:no-repeat;

    overflow:hidden;
}

/* ================= TOP HEADER ================= */

.top-header{
    position:relative;
    z-index:100;
    width:100%;
    padding-top:150px;
    text-align:center;
}

/* ================= TOP LOGO SECTION ================= */

.top-logo-section{
    display:flex;
    justify-content:center;
    align-items:center;
    gap:18px;
    margin-bottom:20px;
    flex-wrap:wrap;
}

/* ================= ROUND LOGO ================= */

.logo{
    width:95px;
    height:95px;
    border-radius:50%;
    object-fit:cover;
    background:white;
    padding:6px;
    box-shadow:0 6px 20px rgba(0,0,0,0.3);
}

/* ================= COMPANY DETAILS ================= */

.company-details h2{
    color:white;
    font-size:45px;
    font-weight:750;
    margin-bottom:3px;
}

.company-details p{
    color:#f5f5f5;
    font-size:18px;
    font-weight:600;
    margin-bottom:4px;
}

.company-details span{
    color:#7CFC00;
    font-size:16px;
    font-weight:700;
    letter-spacing:1px;
}

/* ================= MAIN TITLE ================= */

.main-title{
    color:rgb(226, 224, 224);
    font-size:70px;
    font-weight:750;
    letter-spacing:2px;
    line-height:1.1;
    margin-bottom:18px;
    text-shadow:5 15px 30px rgba(0,0,0,0.4);
}

/* ================= TAG TEXT ================= */

.tag-text{
    display:flex;
    justify-content:center;
    align-items:center;
    gap:12px;
    flex-wrap:wrap;
    font-size:28px;
    font-weight:700;
    margin-bottom:40px;
    color:white;
}

.blue-text{color:#29b6f6;}
.green-text{color:#2ecc71;}
.orange-text{color:#ffa726;}
.purple-text{color:#c084fc;}

/* ================= LOGIN BUTTON ================= */

.login-btn{
    display:inline-flex;
    align-items:center;
    gap:14px;
    padding:20px 60px;
    border-radius:18px;
    background:linear-gradient(135deg,#2979ff,#001b68);
    color:white;
    text-decoration:none;
    font-size:30px;
    font-weight:700;
    box-shadow:0 10px 30px rgba(0,0,0,0.3);
    transition:0.4s;
}

.login-btn:hover{
    transform:translateY(-5px) scale(1.03);
    box-shadow:0 18px 35px rgba(0,0,0,0.35);
}

/* ================= WAVE ================= */

.wave{
    position:absolute;
    bottom:-2px;
    left:0;
    width:100%;
}

/* ================= DEPARTMENTS SECTION ================= */

.departments-section{
    position:relative;
    margin-top:-40px;
    z-index:100;
    padding:20px 60px 80px;
}

/* ================= TITLE ================= */

.department-title{
    text-align:center;
    font-size:54px;
    color:#001b68;
    font-weight:800;
    margin-bottom:45px;
}

/* ================= GRID ================= */

.department-grid{
    display:grid;
    grid-template-columns:repeat(auto-fit,minmax(260px,1fr));
    gap:30px;
}

/* ================= CARD ================= */

.department-card{
    background:white;
    border-radius:28px;
    padding:35px 28px;
    text-align:center;
    position:relative;
    overflow:hidden;
    transition:0.4s;
    box-shadow:0 10px 25px rgba(0,0,0,0.08);
}

.department-card:hover{
    transform:translateY(-12px);
    box-shadow:0 20px 40px rgba(0,0,0,0.15);
}

/* ================= CARD TOP BORDER ================= */

.department-card::before{
    content:'';
    position:absolute;
    top:0;
    left:0;
    width:100%;
    height:7px;
}

/* ================= COLORS ================= */

.etm::before{background:#1265ff;}
.esi::before{background:#00c853;}
.esii::before{background:#ff9800;}
.esiii::before{background:#8e24aa;}
.cs::before{background:#e91e63;}
.hr::before{background:#2dc84d;}
.roads::before{background:#795548;}
.horti::before{background:#43a047;}
.civil::before{background:#fb8c00;}
.wsd::before{background:#00acc1;}
.finance::before{background:#1565c0;}

/* ================= ICON ================= */

.department-icon{
    width:100px;
    height:100px;
    border-radius:50%;
    margin:auto;
    display:flex;
    align-items:center;
    justify-content:center;
    font-size:42px;
    color:white;
    margin-bottom:28px;
}

/* ================= ICON COLORS ================= */

.bg1{background:#1265ff;}
.bg2{background:#00c853;}
.bg3{background:#ff9800;}
.bg4{background:#8e24aa;}
.bg5{background:#e91e63;}
.bg6{background:#2dc84d;}
.bg7{background:#795548;}
.bg8{background:#43a047;}
.bg9{background:#fb8c00;}
.bg10{background:#00acc1;}
.bg11{background:#1565c0;}

/* ================= CARD TEXT ================= */

.department-card h2{
    font-size:28px;
    color:#001b68;
    margin-bottom:12px;
    font-weight:700;
}

.department-card p{
    color:#666;
    font-size:15px;
    line-height:1.8;
    margin-bottom:25px;
    min-height:55px;
}

/* ================= BUTTON ================= */

.view-btn{
    display:inline-block;
    padding:12px 28px;
    border-radius:12px;
    color:white;
    text-decoration:none;
    font-size:15px;
    font-weight:600;
    transition:0.3s;
}

.view-btn:hover{
    transform:scale(1.05);
}

/* ================= FOOTER ================= */

.footer{
    background:#001b68;
    color:white;
    text-align:center;
    padding:22px;
    font-size:18px;
    font-weight:600;
    letter-spacing:1px;
}

/* ================= RESPONSIVE ================= */

@media(max-width:1200px){

.main-title{
    font-size:58px;
}

.department-grid{
    grid-template-columns:repeat(3,1fr);
}

}

@media(max-width:992px){

.hero-section{
    min-height:850px;
}

.main-title{
    font-size:46px;
}

.department-grid{
    grid-template-columns:repeat(2,1fr);
}

}

@media(max-width:768px){

.top-header{
    padding:20px;
}

.logo{
    width:80px;
    height:80px;
}

.company-details h2{
    font-size:24px;
}

.main-title{
    font-size:34px;
}

.tag-text{
    font-size:18px;
}

.login-btn{
    font-size:22px;
    padding:16px 40px;
}

.department-title{
    font-size:36px;
}

.departments-section{
    padding:20px;
}

.department-grid{
    grid-template-columns:1fr;
}

}

</style>

</head>

<body>

<!-- ================= HERO SECTION ================= -->

<section class="hero-section">

<!-- ================= TOP HEADER ================= -->

<div class="top-header">

<div class="top-logo-section">

<!-- CHANGE LOGO IMAGE -->
<img src="../assets/images/image3.jpeg" class="logo">

<div class="company-details">

<h2>NLC INDIA LIMITED</h2>

<p>(NAVRATNA - GOVERNMENT OF INDIA ENTERPRISE)</p>

<span>CREATING WEALTH FOR WELLBEING</span>

</div>

</div>

<h1 class="main-title">
DESPATCH MONITORING SYSTEM
</h1>

<h3 class="tag-text">

<span class="blue-text">Track</span>

|

<span class="green-text">Monitor</span>

|

<span class="orange-text">Manage</span>

|

<span class="purple-text">Deliver</span>

</h3>

<a href="login.asp" class="login-btn">

<i class="fa-solid fa-right-to-bracket"></i>

LOGIN

</a>

</div>

<!-- ================= WAVE ================= -->

<svg class="wave" viewBox="0 0 1440 320">

<path fill="#eef3ff" fill-opacity="1"
d="M0,224L80,213.3C160,203,320,181,480,186.7C640,192,800,224,960,224C1120,224,1280,192,1360,176L1440,160L1440,320L1360,320C1280,320,1120,320,960,320C800,320,640,320,480,320C320,320,160,320,80,320L0,320Z">

</path>

</svg>

</section>

<!-- ================= DEPARTMENTS ================= -->

<section class="departments-section">

<h1 class="department-title">
ALL DIVISIONS
</h1>

<div class="department-grid">

<div class="department-card etm">

<div class="department-icon bg1">
<i class="fa-solid fa-industry"></i>
</div>

<h2>ETM</h2>

<p>Engineering Technical Management</p>

<a href="#" class="view-btn bg1">
View Details
</a>

</div>

<div class="department-card esi">

<div class="department-icon bg2">
<i class="fa-solid fa-bolt"></i>
</div>

<h2>ES-I</h2>

<p>Estate - I</p>

<a href="#" class="view-btn bg2">
View Details
</a>

</div>

<div class="department-card esii">

<div class="department-icon bg3">
<i class="fa-solid fa-gears"></i>
</div>

<h2>ES-II</h2>

<p>Estate - II</p>

<a href="#" class="view-btn bg3">
View Details
</a>

</div>

<div class="department-card esiii">

<div class="department-icon bg4">
<i class="fa-solid fa-microchip"></i>
</div>

<h2>ES-III</h2>

<p>Estate - III</p>

<a href="#" class="view-btn bg4">
View Details
</a>

</div>

<div class="department-card cs">

<div class="department-icon bg5">
<i class="fa-solid fa-computer"></i>
</div>

<h2>CS</h2>

<p>Computer Services</p>

<a href="#" class="view-btn bg5">
View Details
</a>

</div>

<div class="department-card hr">

<div class="department-icon bg6">
<i class="fa-solid fa-users"></i>
</div>

<h2>HR</h2>

<p>Human Resource Management</p>

<a href="#" class="view-btn bg6">
View Details
</a>

</div>

<div class="department-card roads">

<div class="department-icon bg7">
<i class="fa-solid fa-road"></i>
</div>

<h2>ROADS</h2>

<p>Road Infrastructure Division</p>

<a href="#" class="view-btn bg7">
View Details
</a>

</div>

<div class="department-card horti">

<div class="department-icon bg8">
<i class="fa-solid fa-leaf"></i>
</div>

<h2>HORTICULTURE</h2>

<p>Green Environment Department</p>

<a href="#" class="view-btn bg8">
View Details
</a>

</div>

<div class="department-card civil">

<div class="department-icon bg9">
<i class="fa-solid fa-building"></i>
</div>

<h2>CIVIL</h2>

<p>Civil Construction Division</p>

<a href="#" class="view-btn bg9">
View Details
</a>

</div>

<div class="department-card wsd">

<div class="department-icon bg10">
<i class="fa-solid fa-faucet-drip"></i>
</div>

<h2>WSD</h2>

<p>Water Supply Department</p>

<a href="#" class="view-btn bg10">
View Details
</a>

</div>

<div class="department-card finance">

<div class="department-icon bg11">
<i class="fa-solid fa-indian-rupee-sign"></i>
</div>

<h2>FINANCE</h2>

<p>Finance & Accounts Department</p>

<a href="#" class="view-btn bg11">
View Details
</a>

</div>

</div>

</section>

<!-- ================= FOOTER ================= -->

<div class="footer">

SECURE | TRANSPARENT | EFFICIENT | NLC INDIA LIMITED

</div>

</body>

</html>

