// Reads the spreadsheet away from the page, so a bad file cannot touch or freeze it.
importScripts('xlsx.full.min.js');
onmessage=e=>{try{const wb=XLSX.read(e.data,{type:'array'});const p=wb.Props||{};
 postMessage({sheets:wb.SheetNames.map(n=>({name:n,aoa:XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:'',raw:true,blankrows:false})})),props:[p.Application,p.Author||p.Company].filter(Boolean).join(' ')})}
 catch(x){postMessage({error:String(x&&x.message||x)})}};
