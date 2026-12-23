const {makeBackend,openApp,waitIdle}=require('./harness');const fs=require('fs');
(async()=>{
  const be=makeBackend();be.sheets.Settings=[{id:'settings',address:'A',phone:'9',gstEnabled:true,gstStartDate:'2026-04-01',updatedAt:'2026-01-01T00:00:00.000Z'}];
  const invs=[];for(let k=1;k<=12;k++){const items=[];for(let j=0;j<((k*7)%17)+1;j++)items.push({desc:'Suit '+k+'-'+j,hsn:'540754',qty:1,unitPrice:1000});
    invs.push({id:'I'+k,invNo:'INV/2026-27/0'+(10+k),invDate:'2026-11-'+String(k+1).padStart(2,'0'),grandTotal:1000*items.length,shipping:0,discount:0,isGST:true,invoiceStatus:'Active',custName:'Customer '+k,custAddress:'House '+k+', Street, City, Punjab 151001',custPhone:'9876543210',custState:'Punjab',isIntra:true,itemsArr:items,updatedAt:'2026-11-01T00:00:00Z'});}
  be.sheets.Invoices=invs.map(x=>Object.assign({},x,{itemsArr:JSON.stringify(x.itemsArr)}));
  const page=await openApp(be,{vc_inv:invs,vc_s:{address:'A',phone:'9',bizName:'Vismaad',gstEnabled:true,gstStartDate:'2026-04-01'}});
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  const b64=await page.evaluate(async()=>{const p=gpBuild({invoices,creditNotes,debitNotes},'2026-11');const blob=await _vcHtmlPdfBlob(gpPdfHtml(p));
    const ab=await blob.arrayBuffer();let s='';new Uint8Array(ab).forEach(c=>s+=String.fromCharCode(c));return btoa(s);});
  fs.writeFileSync(process.argv[2]||'/tmp/pack.pdf',Buffer.from(b64,'base64'));await page.close2();
})();
