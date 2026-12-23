const {makeBackend,openApp,waitIdle}=require('./harness');
(async()=>{
  for(const [n,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
    const be=makeBackend();be.sheets.Settings=[{id:'settings',address:'A',phone:'9',gstEnabled:true,gstStartDate:'2026-04-01',updatedAt:'2026-01-01T00:00:00.000Z'}];
    const it=(d,h,p)=>({desc:d,hsn:h,qty:1,unitPrice:p});
    const invs=[['a','INV/2026-27/017','2026-11-14','Punjab',1050,[it('Stock count 97','540754',1050)]],['b','INV/2026-27/018','2026-11-15','Uttarakhand',1100,[it('Khadi Muslin','551512',1050)]],['c','INV/2026-27/020','2026-11-19','Punjab',850,[it('Toosh','510810',800)],'Cancelled']]
      .map(([id,no,d,st,g,items,s])=>({id,invNo:no,invDate:d,grandTotal:g,shipping:g===1100||g===850?50:0,discount:0,isGST:true,invoiceStatus:s||'Active',custName:'Cust '+id,custState:st,isIntra:st==='Punjab',itemsArr:items,updatedAt:'2026-11-01T00:00:00Z'}));
    be.sheets.Invoices=invs.map(x=>Object.assign({},x,{itemsArr:JSON.stringify(x.itemsArr)}));
    const page=await openApp(be,{vc_inv:invs,vc_s:{address:'A',phone:'9',bizName:'Vismaad Creations',gstEnabled:true,gstStartDate:'2026-04-01'}});
    await page.setViewportSize(vp);await page.clock.setFixedTime(new Date('2026-12-01T10:00:00+05:30'));
    await page.waitForTimeout(1500);await waitIdle(page,60000);
    await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(300);
    await page.locator('#dash-gst').screenshot({path:'/tmp/gp_card_'+n+'.png'});
    await page.click('#dash-gst-open');await page.waitForTimeout(300);
    await page.screenshot({path:'/tmp/gp_modal_'+n+'.png'});
    await page.close2();
  }
})();
