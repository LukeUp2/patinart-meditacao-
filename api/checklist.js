import {put,list,del} from '@vercel/blob';
import ExcelJS from 'exceljs';
import {timingSafeEqual} from 'node:crypto';
const names=(process.env.PATINART_NAMES||'').split('|').map(n=>n.trim()).filter(Boolean).sort((a,b)=>a.localeCompare(b,'pt-BR'));
export function currentDay(now=new Date()){
 const parts=new Intl.DateTimeFormat('en-CA',{timeZone:'America/Manaus',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(now);
 const p=Object.fromEntries(parts.map(x=>[x.type,x.value]));return p.year+'-'+p.month+'-'+p.day;
}
function authorized(req){const key=process.env.LEADER_ACCESS_CODE;if(!key)return false;const a=Buffer.from(req.headers.authorization||'');const b=Buffer.from('Bearer '+key);return a.length===b.length&&timingSafeEqual(a,b)}
export default async function handler(req,res){
 res.setHeader('Cache-Control','no-store');
 if(!authorized(req))return res.status(401).json({error:'Código de acesso inválido'});
 if(!names.length)return res.status(503).json({error:'Lista ainda não configurada'});
 const date=currentDay(),prefix='meditacao/'+date+'/';
 try{
  if(req.method==='POST'){
   const {id,checked,date:requested}=typeof req.body==='string'?JSON.parse(req.body):req.body||{};
   if(requested!==date)return res.status(409).json({error:'O dia mudou'});
   if(!Number.isInteger(id)||!names[id]||typeof checked!=='boolean')return res.status(400).end();
   const path=prefix+id+'.json';
   if(checked)await put(path,'true',{access:'private',allowOverwrite:true,addRandomSuffix:false});
   else await del(path);
   return res.json({ok:true,date});
  }
  if(req.method!=='GET')return res.status(405).end();
  if(req.query?.export==='1'&&req.query?.date!==date)return res.status(409).json({error:'O dia mudou'});
  const {blobs}=await list({prefix});
  const paths=new Set(blobs.map(b=>b.pathname));
  const rows=names.map((name,id)=>({name,id,checked:paths.has(prefix+id+'.json')}));
  if(req.query?.export==='1'){
   const wb=new ExcelJS.Workbook();const ws=wb.addWorksheet('Meditação');
   ws.mergeCells('A1:B1');ws.getCell('A1').value='Ministério Patinart — '+date.split('-').reverse().join('/');ws.getCell('A1').font={bold:true,size:14};
   ws.getRow(2).values=['Nome','Meditação'];ws.getRow(2).font={bold:true};ws.getColumn(1).width=32;ws.getColumn(2).width=20;
   rows.forEach(r=>ws.addRow([r.name,r.checked?'Realizada':'Pendente']));ws.views=[{state:'frozen',ySplit:2}];
   res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');res.setHeader('Content-Disposition','attachment; filename="Patinart-Meditacao-'+date+'.xlsx"');return res.send(Buffer.from(await wb.xlsx.writeBuffer()));
  }
  return res.json({date,rows});
 }catch(e){console.error(e.message);return res.status(503).json({error:'Não foi possível sincronizar. Tente novamente.'})}
}
