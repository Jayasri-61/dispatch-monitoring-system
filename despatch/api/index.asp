
<%@ Language="VBScript" %>

<!--#include file="db_connection.asp"-->

<%

' ================= TOTAL INWARD =================

Dim rsInward
Dim totalInward

Set rsInward = conn.Execute("SELECT COUNT(*) AS total FROM inward_tapal WHERE status_flag <> 'D'")

If Not rsInward.EOF Then
    totalInward = rsInward("total")
Else
    totalInward = 0
End If


' ================= TOTAL OUTWARD =================

Dim rsOutward
Dim totalOutward

Set rsOutward = conn.Execute("SELECT COUNT(*) AS total FROM outward_tapal WHERE status_flag <> 'D'")

If Not rsOutward.EOF Then
    totalOutward = rsOutward("total")
Else
    totalOutward = 0
End If


' ================= HOLD TAPALS =================

Dim rsHold
Dim holdCount

Set rsHold = conn.Execute( _
"SELECT COUNT(*) AS totalHold FROM outward_tapal " & _
"WHERE tapal_status = 'HOLD'")

If Not rsHold.EOF Then
    holdCount = rsHold("totalHold")
Else
    holdCount = 0
End If


' ================= ACTIVE / MOVING TAPALS =================

Dim rsActive
Dim activeCount

Set rsActive = conn.Execute( _
"SELECT COUNT(*) AS totalActive FROM outward_tapal " & _
"WHERE ISNULL(status_flag,'') <> 'D' " & _
"AND ISNULL(tapal_status,'') <> 'HOLD'")

If Not rsActive.EOF Then
    activeCount = rsActive("totalActive")
Else
    activeCount = 0
End If
' ================= DIVISION LIST =================

Dim divList
divList = Array("CIVIL","CS","ES-I","ES-II","ES-III","ETM","FINANCE","HORTICULTURE","HR","ROADS","WSD","OTHERS")

Dim holdDiv(11)
Dim recvDiv(11)

Dim i
For i = 0 To 11
    holdDiv(i) = 0
    recvDiv(i) = 0
Next


' ================= HOLD (OUTWARD) DIVISION WISE =================

Dim rsHoldDiv
Set rsHoldDiv = conn.Execute( _
"SELECT division, COUNT(*) AS total " & _
"FROM outward_tapal " & _
"WHERE tapal_status='HOLD' " & _
"GROUP BY division")

Do Until rsHoldDiv.EOF

For i = 0 To 11
    If UCase(Trim(rsHoldDiv("division"))) = divList(i) Then
        holdDiv(i) = rsHoldDiv("total")
    End If
Next

rsHoldDiv.MoveNext
Loop


' ================= RECEIVED (INWARD) DIVISION WISE =================

Dim rsRecvDiv
Set rsRecvDiv = conn.Execute( _
"SELECT division, COUNT(*) AS total " & _
"FROM inward_tapal " & _
"WHERE ISNULL(status_flag,'') <> 'D' " & _
"GROUP BY division")

Do Until rsRecvDiv.EOF

    For i = 0 To 11
        If UCase(Trim(rsRecvDiv("division"))) = divList(i) Then
            recvDiv(i) = rsRecvDiv("total")
        End If
    Next

    rsRecvDiv.MoveNext
Loop
%>

<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">

<title>NLC Dispatch Monitoring System</title>

<!--#include file="../includes/header.asp"-->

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

/* ================= DARK MODE ================= */

body.dark-mode .card,
body.dark-mode .chart-box{
    background:#1e293b !important;
    color:white !important;
}

body.dark-mode h1,
body.dark-mode h2,
body.dark-mode h3,
body.dark-mode h4,
body.dark-mode h5,
body.dark-mode p,
body.dark-mode span,
body.dark-mode small,
body.dark-mode label{
    color:white !important;
}

/* ================= DASHBOARD ================= */

.dashboard{
    padding:25px;
}

.cards{
    display:grid;
    grid-template-columns:repeat(4,1fr);
    gap:20px;
    margin-bottom:25px;
}

.card{
    background:white;
    border-radius:18px;
    padding:25px;
    box-shadow:0 3px 10px rgba(0,0,0,0.08);
}

.card-top{
    display:flex;
    justify-content:space-between;
    align-items:center;
}

/* ================= ICONS ================= */

.card-icon{
    width:70px;
    height:70px;
    border-radius:50%;
    display:flex;
    align-items:center;
    justify-content:center;
    color:white;
    font-size:30px;
    font-weight:bold;
}

.blue{
    background:#1265ff;
}

.green{
    background:#2dc84d;
}

.orange{
    background:#ff8a00;
}

.red{
    background:#ff2d2d;
}

.icon-inward::before{
    content:"⬇";
}

.icon-outward::before{
    content:"➤";
}

.icon-pending::before{
    content:"⌛";
}

.icon-delete::before{
    content:"🗑";
}

/* ================= TEXT ================= */

.card h2{
    font-size:18px;
    margin-bottom:8px;
    color:#555;
}

.card h1{
    font-size:42px;
    margin:0;
}

.card small{
    color:#777;
}

/* ================= PROGRESS ================= */

.progress{
    margin-top:18px;
    width:100%;
    height:8px;
    background:#eee;
    border-radius:20px;
    overflow:hidden;
}

.progress div{
    height:100%;
}

.p1{
    width:90%;
    background:#1265ff;
}

.p2{
    width:85%;
    background:#2dc84d;
}

.p3{
    width:70%;
    background:#ff8a00;
}

.p4{
    width:92%;
    background:#ff2d2d;
}

/* ================= CHARTS ================= */

.charts{
    display:grid;
    grid-template-columns:repeat(2, 1fr);
    gap:20px;
}

.chart-box{
    background:white;
    border-radius:18px;
    padding:20px;
    box-shadow:0 3px 10px rgba(0,0,0,0.08);
}

.chart-box h2{
    margin-bottom:20px;
    color:#001b68;
}

/* ================= RESPONSIVE ================= */

@media(max-width:1100px){

.cards{
    grid-template-columns:repeat(2,1fr);
}

.charts{
    grid-template-columns:1fr;
}

}

@media(max-width:700px){

.cards{
    grid-template-columns:1fr;
}

}

</style>

</head>

<body>

<div class="dashboard">

<!-- ================= CARDS ================= -->

<div class="cards">

<!-- TOTAL INWARD -->

<div class="card">

<div class="card-top">

<div>
<h2>TOTAL INWARD</h2>
<h1><%=totalInward%></h1>
<small>Live Database Count</small>
</div>

<div class="card-icon blue icon-inward"></div>

</div>

<div class="progress">
<div class="p1"></div>
</div>

</div>

<!-- TOTAL OUTWARD -->

<div class="card">

<div class="card-top">

<div>
<h2>TOTAL OUTWARD</h2>
<h1><%=totalOutward%></h1>
<small>Live Database Count</small>
</div>

<div class="card-icon green icon-outward"></div>

</div>

<div class="progress">
<div class="p2"></div>
</div>

</div>

<!-- HOLD -->

<div class="card">

<div class="card-top">

<div>
<h2>RECEIVED TAPALS</h2>
<h1><%=holdCount%></h1>
<small>Final Holder</small>
</div>

<div class="card-icon orange icon-pending"></div>

</div>

<div class="progress">
<div class="p3"></div>
</div>

</div>

<!-- UNHOLD -->

<div class="card">

<div class="card-top">

<div>
<h2>ACTIVE TAPALS</h2>
<h1><%=activeCount%></h1>
<small>Moving / In Progress</small>
</div>

<div class="card-icon red">⚙</div>

</div>

<div class="progress">
<div class="p4"></div>
</div>

</div>

</div>

<!-- ================= CHARTS ================= -->

<div class="charts">

<!-- LINE CHART -->

<div class="chart-box">

<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:20px;flex-wrap:wrap;gap:15px;">

<h2 style="margin:0;">MONTHLY / WEEKLY TAPAL TREND</h2>

<div style="display:flex;gap:12px;">

<select id="chartType"
style="padding:10px 14px;border:1px solid #ddd;border-radius:10px;">

<option value="monthly">Monthly</option>
<option value="weekly">Weekly</option>

</select>

<select id="moduleFilter"
style="padding:10px 14px;border:1px solid #ddd;border-radius:10px;">

<option value="both">Inward + Outward</option>
<option value="inward">Only Inward</option>
<option value="outward">Only Outward</option>

</select>

</div>

</div>

<canvas id="lineChart"></canvas>

</div>

<!-- ================= NEW CHARTS ================= -->

<div class="charts">

<!-- RECEIVED DIVISION DONUT -->

<div class="chart-box">

<h2>RECEIVED TAPAL - DIVISION WISE</h2>

<canvas id="recvDonut"></canvas>

</div>

<!-- HOLD DIVISION DONUT -->

<div class="chart-box">

<h2>Active TAPAL - DIVISION WISE</h2>

<canvas id="holdDonut"></canvas>

</div>

</div>
</div>

</div>


<!-- OFFLINE CHART JS -->

<script src="../assets/chart.js"></script>

<script>

/* ================= DATA ================= */

var monthlyLabels = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

var monthlyInward = [
12,18,15,20,25,30,22,28,26,32,35,40
];

var monthlyOutward = [
8,10,12,15,18,20,19,24,21,27,30,34
];

var weeklyLabels = ['Week 1','Week 2','Week 3','Week 4'];

var weeklyInward = [
10,15,18,12
];

var weeklyOutward = [
7,9,11,14
];

/* ================= LINE CHART ================= */

var chartCanvas = document.getElementById("lineChart");

var lineChart = new Chart(chartCanvas,{

type:'line',

data:{
labels:monthlyLabels,

datasets:[

{
label:'Inward',
data:monthlyInward,
borderColor:'#1265ff',
backgroundColor:'rgba(18,101,255,0.1)',
fill:true,
tension:0.4
},

{
label:'Outward',
data:monthlyOutward,
borderColor:'#2dc84d',
backgroundColor:'rgba(45,200,77,0.1)',
fill:true,
tension:0.4
}

]
},

options:{
responsive:true,

interaction:{
mode:'index',
intersect:false
},

plugins:{
legend:{
display:true
},
tooltip:{
enabled:true
}
},

scales:{
y:{
beginAtZero:true,
grid:{
color:'#e5e7eb'
}
},
x:{
grid:{
display:false
}
}
}

}

});

/* ================= FILTER ================= */

document.getElementById("chartType").addEventListener("change",updateChart);

document.getElementById("moduleFilter").addEventListener("change",updateChart);

function updateChart(){

var type = document.getElementById("chartType").value;

var module = document.getElementById("moduleFilter").value;

/* LABELS */

if(type == "monthly"){

lineChart.data.labels = monthlyLabels;

}else{

lineChart.data.labels = weeklyLabels;

}

/* RESET */

lineChart.data.datasets = [];

/* BOTH */

if(module == "both"){

lineChart.data.datasets.push({

label:'Inward',

data:(type == "monthly") ? monthlyInward : weeklyInward,

borderColor:'#1265ff',

backgroundColor:'rgba(18,101,255,0.1)',

fill:true,

tension:0.4

});

lineChart.data.datasets.push({

label:'Outward',

data:(type == "monthly") ? monthlyOutward : weeklyOutward,

borderColor:'#2dc84d',

backgroundColor:'rgba(45,200,77,0.1)',

fill:true,

tension:0.4

});

}

/* ONLY INWARD */

else if(module == "inward"){

lineChart.data.datasets.push({

label:'Inward',

data:(type == "monthly") ? monthlyInward : weeklyInward,

borderColor:'#1265ff',

backgroundColor:'rgba(18,101,255,0.1)',

fill:true,

tension:0.4

});

}

/* ONLY OUTWARD */

else if(module == "outward"){

lineChart.data.datasets.push({

label:'Outward',

data:(type == "monthly") ? monthlyOutward : weeklyOutward,

borderColor:'#2dc84d',

backgroundColor:'rgba(45,200,77,0.1)',

fill:true,

tension:0.4

});

}

lineChart.update();

}

//* ================= HOLD DIVISION DONUT ================= */

new Chart(document.getElementById("holdDonut"),{

type:'doughnut',

data:{

labels:[
"CIVIL","CS","ES-I","ES-II","ES-III","ETM",
"FINANCE","HORTICULTURE","HR","ROADS","WSD","OTHERS"
],

datasets:[{
data:[
<%=holdDiv(0)%>,
<%=holdDiv(1)%>,
<%=holdDiv(2)%>,
<%=holdDiv(3)%>,
<%=holdDiv(4)%>,
<%=holdDiv(5)%>,
<%=holdDiv(6)%>,
<%=holdDiv(7)%>,
<%=holdDiv(8)%>,
<%=holdDiv(9)%>,
<%=holdDiv(10)%>,
<%=holdDiv(11)%>
],

backgroundColor:[
'#ff4d4d','#ff884d','#ffb84d','#ffd24d',
'#b3ff66','#66ffcc','#66b3ff','#4d79ff',
'#a366ff','#ff66cc','#ff6666','#999999'
],

borderWidth:1,
borderColor:'#fff'

}]
},

options:{
responsive:true,
plugins:{
legend:{ position:'bottom' }
},
cutout:'60%'
}

});


/* ================= RECEIVED DIVISION DONUT ================= */

new Chart(document.getElementById("recvDonut"),{

type:'doughnut',

data:{

labels:[
"CIVIL","CS","ES-I","ES-II","ES-III","ETM",
"FINANCE","HORTICULTURE","HR","ROADS","WSD","OTHERS"
],

datasets:[{
data:[
<%=recvDiv(0)%>,
<%=recvDiv(1)%>,
<%=recvDiv(2)%>,
<%=recvDiv(3)%>,
<%=recvDiv(4)%>,
<%=recvDiv(5)%>,
<%=recvDiv(6)%>,
<%=recvDiv(7)%>,
<%=recvDiv(8)%>,
<%=recvDiv(9)%>,
<%=recvDiv(10)%>,
<%=recvDiv(11)%>
],

backgroundColor:[
'#4da6ff','#66cc66','#ffcc66','#ff9966',
'#99ccff','#cc99ff','#ff6699','#66ffff',
'#ffb366','#c2c2f0','#ff6666','#b3b3b3'
],

borderWidth:1,
borderColor:'#fff'

}]
},

options:{
responsive:true,
plugins:{
legend:{ position:'bottom' }
},
cutout:'60%'
}

});

</script>


<!--#include file="../includes/footer.asp"-->

</body>
</html>
