let inventory=[];
let totalSales=0;

const ctx=document.getElementById("salesChart");

const chart=new Chart(ctx,{
type:"line",
data:{
labels:[],
datasets:[{
label:"Sales",
data:[],
borderWidth:2
}]
}
});

function updateDashboard(){

let totalProducts=inventory.length;

let totalStock=inventory.reduce((sum,p)=>sum+p.stock,0);

let capital=inventory.reduce((sum,p)=>sum+(p.stock*p.price),0);

let turnover=(totalSales/(totalStock||1)).toFixed(2);

document.getElementById("totalProducts").innerText=totalProducts;
document.getElementById("totalStock").innerText=totalStock;
document.getElementById("totalSales").innerText=totalSales;
document.getElementById("capital").innerText="₹"+capital;
document.getElementById("turnover").innerText=turnover;

}

function updateProductDropdown(){

let dropdown=document.getElementById("productFilter");

dropdown.innerHTML='<option value="all">All Products</option>';

inventory.forEach(p=>{

let option=document.createElement("option");
option.value=p.name;
option.text=p.name;
dropdown.appendChild(option);

});

}

function aiSuggestion(product){

if(product.sales.length<3) return "Collecting data";

let total=product.sales.reduce((sum,s)=>sum+s.qty,0);

let avg=total/product.sales.length;

let recommended=Math.ceil(avg*7);

return "AI suggests reorder "+recommended+" units";

}

function render(){

let table=document.getElementById("inventory");

table.innerHTML=`<tr>
<th>Product</th>
<th>Stock</th>
<th>Reorder Level</th>
<th>Sell Qty</th>
<th>Sell</th>
<th>Supplier Order</th>
<th>Delete</th>
<th>AI Recommendation</th>
</tr>`;

inventory.forEach((p,i)=>{

let row=table.insertRow();

if(p.stock<=p.threshold) row.classList.add("low");

row.insertCell(0).innerText=p.name;
row.insertCell(1).innerText=p.stock;
row.insertCell(2).innerText=p.threshold;

let qty=row.insertCell(3);
qty.innerHTML=`<input type="number" id="qty${i}" value="1" style="width:60px">`;

row.insertCell(4).innerHTML=`<button onclick="sell(${i})">Sell</button>`;

row.insertCell(5).innerHTML=`<button class="supplierBtn" onclick="supplierOrder(${i})">Order</button>`;

row.insertCell(6).innerHTML=`<button class="deleteBtn" onclick="deleteProduct(${i})">Delete</button>`;

let suggestion=row.insertCell(7);

if(p.stock<=p.threshold) suggestion.innerText=aiSuggestion(p);
else suggestion.innerText="Stock Healthy";

});

updateDashboard();
updateProductDropdown();
updateReport();

}

function addProduct(){

let name=document.getElementById("name").value;
let stock=parseInt(document.getElementById("stock").value);
let threshold=parseInt(document.getElementById("threshold").value);
let price=parseFloat(document.getElementById("price").value);

let existing=inventory.find(p=>p.name.toLowerCase()==name.toLowerCase());

if(existing){
existing.stock+=stock;
}else{
inventory.push({
name,
stock,
threshold,
price,
sales:[]
});
}

render();

}

function deleteProduct(i){

inventory.splice(i,1);
render();

}

function supplierOrder(i){

let qty=prompt("Enter supplier order quantity");

if(qty===null) return;

qty=parseInt(qty);

if(isNaN(qty)||qty<=0){
alert("Invalid quantity");
return;
}

inventory[i].stock+=qty;

render();

}

function sell(i){

let qty=parseInt(document.getElementById("qty"+i).value);
let date=document.getElementById("salesDate").value;

if(!date){
alert("Select sales date");
return;
}

if(qty<=inventory[i].stock){

inventory[i].stock-=qty;

totalSales+=qty;

inventory[i].sales.push({
date:date,
qty:qty
});

updateChart();
render();

}else{

alert("Not enough stock");

}

}

function updateChart(){

let product=document.getElementById("productFilter").value;
let mode=document.getElementById("viewMode").value;

let salesMap={};

inventory.forEach(p=>{

if(product==="all"||p.name===product){

p.sales.forEach(s=>{

let key=s.date;

let d=new Date(s.date);

if(mode==="weekly"){
let week=Math.ceil(d.getDate()/7);
key=d.getFullYear()+"-W"+week;
}

if(mode==="monthly"){
key=d.getFullYear()+"-"+(d.getMonth()+1);
}

if(!salesMap[key]) salesMap[key]=0;

salesMap[key]+=s.qty;

});

}

});

chart.data.labels=Object.keys(salesMap);
chart.data.datasets[0].data=Object.values(salesMap);

chart.update();

}

function updateReport(){

let table=document.getElementById("productReport");

table.innerHTML=`<tr>
<th>Product</th>
<th>Total Sales</th>
<th>Current Stock</th>
<th>Inventory Value</th>
</tr>`;

inventory.forEach(p=>{

let sales=p.sales.reduce((sum,s)=>sum+s.qty,0);

let row=table.insertRow();

row.insertCell(0).innerText=p.name;
row.insertCell(1).innerText=sales;
row.insertCell(2).innerText=p.stock;
row.insertCell(3).innerText="₹"+(p.stock*p.price);

});

}

function uploadExcel(){

let file=document.getElementById("excelFile").files[0];

if(!file){
alert("Select Excel file");
return;
}

let reader=new FileReader();

reader.onload=function(e){

let data=new Uint8Array(e.target.result);

let workbook=XLSX.read(data,{type:"array"});

let sheet=workbook.Sheets[workbook.SheetNames[0]];

let rows=XLSX.utils.sheet_to_json(sheet);

rows.forEach(r=>{

inventory.push({
name:r.Product,
stock:parseInt(r.Stock),
threshold:parseInt(r.Reorder),
price:parseFloat(r.Price),
sales:[]
});

});

render();

};

reader.readAsArrayBuffer(file);

}