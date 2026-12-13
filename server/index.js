import 'dotenv/config';
import express from 'express';
import {createHmac,randomUUID,timingSafeEqual} from 'node:crypto';
import ExcelJS from 'exceljs';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
const app=express(); app.use(express.json({limit:'16kb'}));
const menu=[{id:'vanilla',name:'Vanilla Bliss',price:30,description:'Classic creamy vanilla',color:'#f5e6c9',photo:'1563805042-7684c019e1cb'},{id:'chocolate',name:'Choco Heaven',price:40,description:'Rich chocolate indulgence',color:'#e9c8b5',photo:'1560008581-09826d1de69e'},{id:'strawberry',name:'Berry Crush',price:35,description:'Sweet strawberry delight',color:'#f9d0dd',photo:'1501443762994-82bd5dace89a'},{id:'butterscotch',name:'Caramel Crunch',price:45,description:'Buttery caramel goodness',color:'#f6dfaa',photo:'1497034825429-c343d7c6a68f'}];

const equal=(a,b)=>typeof a==='string'&&typeof b==='string'&&Buffer.byteLength(a)===Buffer.byteLength(b)&&timingSafeEqual(Buffer.from(a),Buffer.from(b));
function sign(v){return createHmac('sha256',process.env.SESSION_SECRET).update(v).digest('hex');}
function admin(req,res,next){const [v,s]=String(req.headers.authorization||'').replace(/^Bearer /,'').split('.');if(!process.env.SESSION_SECRET||!v||!equal(s,sign(v))||Number(v.split(':')[0])<=Date.now())return res.status(401).json({error:'Please sign out and log in again'});next();}
async function sheet(action,data={}){if(!process.env.SHEETS_WEBAPP_URL||!process.env.SHEETS_SECRET)throw Error('Google Sheets not configured');const r=await fetch(process.env.SHEETS_WEBAPP_URL,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({secret:process.env.SHEETS_SECRET,action,...data}),signal:AbortSignal.timeout(20000)});const d=await r.json();if(!d.ok)throw Error(d.error||'Spreadsheet operation failed');return d.result;}
const wrap=fn=>(req,res,next)=>Promise.resolve(fn(req,res)).catch(next);
app.get('/api/menu',(_,res)=>res.json(menu));
app.post('/api/orders',wrap(async(req,res)=>{const {name,phone,cart,requestId}=req.body||{};if(typeof name!=='string'||!name.trim()||name.length>100||typeof phone!=='string'||!/^\d{10}$/.test(phone)||!cart||typeof cart!=='object'||typeof requestId!=='string'||!/^[-a-f0-9]{36}$/i.test(requestId))return res.status(400).json({error:'Invalid order details'});const items=[];for(const m of menu){const qty=cart[m.id]??0;if(!Number.isInteger(qty)||qty<0||qty>20)return res.status(400).json({error:'Invalid quantity'});if(qty)items.push({id:m.id,name:m.name,price:m.price,qty});}if(!items.length)return res.status(400).json({error:'Cart is empty'});res.json(await sheet('create',{order:{id:randomUUID(),requestId,name:name.trim(),phone,items,total:items.reduce((s,i)=>s+i.price*i.qty,0),status:'UNPAID',delivery:'PENDING',created:new Date().toISOString()}}));}));
app.get('/api/payment-config',(_,res)=>{const upi=process.env.UPI_ID||'';res.json({upi:/^[a-zA-Z0-9._-]+@[a-zA-Z0-9.-]+$/.test(upi)?upi:''});});
app.post('/api/orders/:id/verify',wrap(async(req,res)=>{const {utr,requestId}=req.body||{};if(typeof utr!=='string'||!/^\d{12}$/.test(utr)||typeof requestId!=='string')return res.status(400).json({error:'Invalid reference'});const o=await sheet('verifyPayment',{id:req.params.id,utr,requestId});res.json({status:o.status,verification:o.verification});}));
app.post('/api/admin/orders/:id/confirm-reference',admin,wrap(async(req,res)=>{res.json(await sheet('confirmReference',{id:req.params.id,utr:req.body?.utr}));}));
app.post('/api/login',(req,res)=>{const p=process.env.ADMIN_PASSWORD;if(!p||p.length<12||!process.env.SESSION_SECRET||process.env.SESSION_SECRET.length<32)return res.status(503).json({error:'Staff credentials not configured'});if(!equal(p,req.body?.password))return res.status(401).json({error:'Invalid password'});const v=`${Date.now()+8*3600000}:${randomUUID()}`;res.json({token:v+'.'+sign(v)});});
app.get('/api/admin/orders',admin,wrap(async(_,res)=>res.json({orders:await sheet('list'),sheetError:''})));
app.get('/api/admin/orders/:id',admin,wrap(async(req,res)=>res.json(await sheet('get',{id:req.params.id}))));
app.post('/api/admin/orders/:id/:action',admin,wrap(async(req,res)=>{if(!['pay','deliver'].includes(req.params.action))return res.sendStatus(400);res.json(await sheet(req.params.action,{id:req.params.id}));}));
app.get('/api/admin/export',admin,wrap(async(_,res)=>{const wb=new ExcelJS.Workbook();const ws=wb.addWorksheet('Orders');ws.addRow(['Order ID','Name','Phone','Items','Amount','Payment','Delivery','Created','Paid at','Delivered at']);for(const o of await sheet('list'))ws.addRow([o.id,o.name,o.phone,o.items.map(i=>`${i.name} x ${i.qty}`).join(', '),o.total,o.status,o.delivery,o.created,o.paidAt||'',o.deliveredAt||'']);res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');res.setHeader('Content-Disposition','attachment; filename="scoop-orders.xlsx"');res.send(Buffer.from(await wb.xlsx.writeBuffer()));}));
app.use('/api',(_,res)=>res.status(404).json({error:'Unknown API route'}));
app.use(express.static('dist'));app.get('*',(_,res)=>res.sendFile(path.resolve('dist/index.html')));
app.use((err,req,res,next)=>{console.error(err.message);if(!res.headersSent)res.status(503).json({error:'Order service unavailable or operation rejected. Check spreadsheet and retry.'});});
export default app;
if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url))app.listen(process.env.PORT||3001);
