const DB_NAME = 'RubyPriceViewerDB';
const STORE_NAME = 'priceList';
const PAGE_SIZE = 40;
let products = [];
let allFiltered = [];
let visibleCount = PAGE_SIZE;

const $ = id => document.getElementById(id);
const fileInput = $('fileInput');
const uploadDialog = $('uploadDialog');

function openDB(){
  return new Promise((resolve,reject)=>{
    const request = indexedDB.open(DB_NAME,1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if(!db.objectStoreNames.contains(STORE_NAME)) db.createObjectStore(STORE_NAME);
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
async function saveData(data){
  const db = await openDB();
  return new Promise((resolve,reject)=>{
    const tx = db.transaction(STORE_NAME,'readwrite');
    tx.objectStore(STORE_NAME).put(data,'current');
    tx.oncomplete = () => {db.close();resolve();};
    tx.onerror = () => {db.close();reject(tx.error);};
  });
}
async function readData(){
  const db = await openDB();
  return new Promise((resolve,reject)=>{
    const tx = db.transaction(STORE_NAME,'readonly');
    const request = tx.objectStore(STORE_NAME).get('current');
    request.onsuccess = () => {db.close();resolve(request.result || null);};
    request.onerror = () => {db.close();reject(request.error);};
  });
}
function showMessage(text,isError=false){
  $('message').textContent = text;
  $('message').style.color = isError ? '#b42318' : '#176b45';
}
function findColumn(headers,expected){return headers.findIndex(h=>String(h).trim().toLowerCase()===expected.toLowerCase());}
function parseNumber(value){
  if(value===null || value===undefined || String(value).trim()==='') return null;
  const cleaned=String(value).replace(/,/g,'').replace(/[₹$]/g,'').trim();
  const n=Number(cleaned);
  return Number.isFinite(n)?n:null;
}
function parseWorkbook(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onerror=()=>reject(new Error('Could not read the selected file.'));
    reader.onload=event=>{
      try{
        const bytes=new Uint8Array(event.target.result);
        const workbook=XLSX.read(bytes,{type:'array'});
        const firstSheet=workbook.SheetNames[0];
        if(!firstSheet) throw new Error('No worksheet found in this Excel file.');
        const rows=XLSX.utils.sheet_to_json(workbook.Sheets[firstSheet],{header:1,defval:''});
        if(rows.length<2) throw new Error('The Excel sheet has no product rows.');
        const headers=rows[0].map(v=>String(v).trim());
        const indexes={
          code:findColumn(headers,'Code'),
          name:findColumn(headers,'Name'),
          purchase:findColumn(headers,'With Tax'),
          a:findColumn(headers,'Sales Rate A'),
          b:findColumn(headers,'Sales Rate B'),
          c:findColumn(headers,'Sales Rate C')
        };
        const missing=Object.entries(indexes).filter(([,i])=>i<0).map(([k])=>k);
        if(missing.length) throw new Error('Required columns not found. Check: Code, Name, With Tax, Sales Rate A, Sales Rate B, Sales Rate C.');
        const data=rows.slice(1).map(row=>({
          code:String(row[indexes.code]??'').trim(),
          name:String(row[indexes.name]??'').trim(),
          purchase:parseNumber(row[indexes.purchase]),
          a:parseNumber(row[indexes.a]),
          b:parseNumber(row[indexes.b]),
          c:parseNumber(row[indexes.c])
        })).filter(p=>p.code||p.name);
        if(!data.length) throw new Error('No products found in the worksheet.');
        resolve(data);
      }catch(error){reject(error);}
    };
    reader.readAsArrayBuffer(file);
  });
}
function formatPrice(value){
  if(value===null || value===undefined) return '—';
  return '₹'+Number(value).toLocaleString('en-IN',{maximumFractionDigits:2});
}
function productCard(p){
  const card=document.createElement('article');
  card.className='product-card';
  const code=document.createElement('div');code.className='product-code';code.textContent=p.code?`Product Code: ${p.code}`:'Product Code: —';
  const name=document.createElement('div');name.className='product-name';name.textContent=p.name||'Unnamed product';
  const row=document.createElement('div');row.className='price-row';
  const purchase=document.createElement('div');purchase.className='purchase';purchase.innerHTML='<span>Purchase Rate</span>';
  const purchaseStrong=document.createElement('strong');purchaseStrong.textContent=formatPrice(p.purchase);purchase.appendChild(purchaseStrong);
  const right=document.createElement('div');right.className='rate-control';
  const select=document.createElement('select');select.setAttribute('aria-label','Select sale rate');
  [['a','Sales Rate A'],['b','Sales Rate B'],['c','Sales Rate C']].forEach(([key,label])=>{const opt=document.createElement('option');opt.value=key;opt.textContent=label;select.appendChild(opt);});
  const sale=document.createElement('div');sale.className='sale-price';sale.textContent=formatPrice(p.a);
  select.addEventListener('change',()=>sale.textContent=formatPrice(p[select.value]));
  right.append(select,sale);row.append(purchase,right);card.append(code,name,row);return card;
}
function renderSearch(query=''){
  const target=$('searchResults');target.replaceChildren();
  if(!products.length){target.innerHTML='<div class="empty">Upload your Excel price list to get started.</div>';return;}
  if(!query.trim()){target.innerHTML='<div class="empty">Enter a product code or name to search.</div>';return;}
  const q=query.trim().toLowerCase();
  const matches=products.filter(p=>p.code.toLowerCase().includes(q)||p.name.toLowerCase().includes(q)).slice(0,60);
  if(!matches.length){target.innerHTML='<div class="empty">No matching products found.</div>';return;}
  matches.forEach(p=>target.appendChild(productCard(p)));
}
function renderAll(reset=true){
  if(reset) visibleCount=PAGE_SIZE;
  const q=$('allSearchInput').value.trim().toLowerCase();
  allFiltered=q?products.filter(p=>p.code.toLowerCase().includes(q)||p.name.toLowerCase().includes(q)):products;
  const target=$('allResults');target.replaceChildren();
  allFiltered.slice(0,visibleCount).forEach(p=>target.appendChild(productCard(p)));
  $('loadMoreBtn').hidden=visibleCount>=allFiltered.length;
  if(!allFiltered.length) target.innerHTML='<div class="empty">No products found.</div>';
}
function updateStatus(filename){
  $('fileStatus').textContent=filename?`Saved file: ${filename}`:'No price list uploaded yet';
  $('productCount').textContent=`${products.length.toLocaleString('en-IN')} products`;
}
async function loadSaved(){
  try{
    const saved=await readData();
    if(saved&&Array.isArray(saved.products)&&saved.products.length){products=saved.products;updateStatus(saved.filename);renderSearch('');renderAll();}
  }catch(error){showMessage('Could not load saved browser data: '+error.message,true);}
}
async function handleFile(file){
  if(!file) return;
  const extension=file.name.toLowerCase().split('.').pop();
  if(!['xls','xlsx'].includes(extension)){showMessage('Please choose an .xls or .xlsx file.',true);return;}
  showMessage('Reading Excel file. Please wait...');
  try{
    if(typeof XLSX==='undefined') throw new Error('Excel parser did not load. Check your internet connection and reload the website.');
    const parsed=await parseWorkbook(file);
    // Save only after parsing succeeds, so a bad upload cannot overwrite the previous list.
    await saveData({products:parsed,filename:file.name,updatedAt:new Date().toISOString()});
    products=parsed;updateStatus(file.name);renderSearch('');renderAll();
    uploadDialog.close();showMessage(`Successfully loaded ${products.length.toLocaleString('en-IN')} products.`);
  }catch(error){showMessage(error.message||'Excel upload failed.',true);}
}
$('uploadBtn').addEventListener('click',()=>uploadDialog.showModal());
$('chooseFileBtn').addEventListener('click',()=>fileInput.click());
$('cancelUploadBtn').addEventListener('click',()=>uploadDialog.close());
fileInput.addEventListener('change',async e=>{await handleFile(e.target.files[0]);fileInput.value='';});
$('searchInput').addEventListener('input',e=>renderSearch(e.target.value));
$('allSearchInput').addEventListener('input',()=>renderAll());
$('loadMoreBtn').addEventListener('click',()=>{visibleCount+=PAGE_SIZE;renderAll(false);});
document.querySelectorAll('.tab').forEach(tab=>tab.addEventListener('click',()=>{
  document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('active',t===tab));
  document.querySelectorAll('.page').forEach(p=>p.classList.toggle('active',p.id===tab.dataset.page));
  if(tab.dataset.page==='allPage') renderAll();
}));
loadSaved();
