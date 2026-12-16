(()=>{
  const P='http://schemas.openxmlformats.org/presentationml/2006/main';
  const A='http://schemas.openxmlformats.org/drawingml/2006/main';
  const $id=id=>document.getElementById(id);
  let templateFile=null;
  const templateInput=$id('reviewPptTemplate'),status=$id('reviewPptStatus'),templateStatus=$id('reviewPptTemplateStatus');
  if(!templateInput)return;
  templateInput.addEventListener('change',()=>{
    templateFile=templateInput.files&&templateInput.files[0]||null;
    templateStatus.textContent=templateFile?'已选择模板：'+templateFile.name:'尚未选择模板';
  });
  $id('reviewPptUseDefault').addEventListener('click',async()=>{
    try{const r=await fetch('./2026年底复盘PPT模板.pptx');if(!r.ok)throw new Error('内置模板暂不可用，请选择本地模板文件');const b=await r.blob();templateFile=new File([b],'2026年底复盘PPT模板.pptx',{type:'application/vnd.openxmlformats-officedocument.presentationml.presentation'});templateStatus.textContent='已载入内置模板：2026年底复盘PPT模板.pptx'}catch(e){templateStatus.textContent=e.message}
  });
  const val=id=>String($id(id)?.value||'').trim();
  const esc=s=>String(s??'').replace(/&/g,'＆').replace(/</g,'＜').replace(/>/g,'＞');
  const money=x=>'￥'+(Number(x)||0).toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:2});
  const pct=x=>(Number(x)||0).toFixed(2)+'%';
  const fmtMonth=x=>String(x||'');
  function summarize(){
    const rows=data.flat().filter(x=>x&&Number.isFinite(Number(x.sale)));
    if(!rows.length)throw new Error('请先在“导入报表”载入月报数据，再生成复盘 PPT。');
    const sum=(list,key)=>list.reduce((s,x)=>s+(Number(x[key])||0),0);
    const months=[...new Set(rows.map(x=>x.month).filter(Boolean))].sort((a,b)=>parseInt(a,10)-parseInt(b,10));
    const byMonth=months.map(month=>{const list=rows.filter(x=>x.month===month),sale=sum(list,'sale'),net=list.reduce((s,x)=>s+(Number.isFinite(Number(x.net))?Number(x.net):rowNet(x)),0),ad=sum(list,'ad'),refund=sum(list,'refund');return{month,list,sale,net,ad,refund,qty:sum(list,'qty'),margin:sale?net/sale*100:0,adRate:sale?ad/sale*100:0,refundRate:sale?refund/sale*100:0}});
    const sale=sum(rows,'sale'),net=rows.reduce((s,x)=>s+(Number.isFinite(Number(x.net))?Number(x.net):rowNet(x)),0),ad=sum(rows,'ad'),refund=sum(rows,'refund'),qty=sum(rows,'qty');
    const products=new Map();for(const x of rows){const key=String(x.msku||x.seller||x.custom||'未标识 SKU'),v=products.get(key)||{key,sale:0,net:0,qty:0};v.sale+=Number(x.sale)||0;v.net+=Number.isFinite(Number(x.net))?Number(x.net):rowNet(x);v.qty+=Number(x.qty)||0;products.set(key,v)}
    return{rows,months,byMonth,sale,net,ad,refund,qty,margin:sale?net/sale*100:0,adRate:sale?ad/sale*100:0,refundRate:sale?refund/sale*100:0,products:[...products.values()].sort((a,b)=>b.sale-a.sale)};
  }
  function setShapeText(shape,text){
    const t=[...shape.getElementsByTagNameNS(A,'t')];if(!t.length)return;
    t[0].textContent=String(text??'');for(let i=1;i<t.length;i++)t[i].textContent='';
    const body=shape.getElementsByTagNameNS(A,'bodyPr')[0];if(body&&!body.getElementsByTagNameNS(A,'normAutofit').length&&!body.getElementsByTagNameNS(A,'spAutoFit').length)body.appendChild(shape.ownerDocument.createElementNS(A,'a:normAutofit'));
  }
  function issueSignals(s){
    const ordered=s.byMonth.filter(x=>x.sale>0);
    if(!ordered.length)return['月报未形成可比较的销售数据','广告占比暂无可比数据','退款率暂无可比数据'];
    const low=[...ordered].sort((a,b)=>a.margin-b.margin)[0],highAd=[...ordered].sort((a,b)=>b.adRate-a.adRate)[0],highRf=[...ordered].sort((a,b)=>b.refundRate-a.refundRate)[0];
    return[low.month+'净毛利率最低（'+pct(low.margin)+'）',highAd.month+'广告占比最高（'+pct(highAd.adRate)+'）',highRf.month+'退款率最高（'+pct(highRf.refundRate)+'）'];
  }
  function contentMap(s){
    const signals=issueSignals(s),issues=[1,2,3].map((n,i)=>val('reviewIssue'+n)||signals[i]),actions=[1,2,3].map(n=>val('reviewAction'+n)||'【待补充】请填写对应行动、负责人、完成时间和验收标准');
    const strategy=val('reviewStrategy').split(/\r?\n/).map(x=>x.trim()).filter(Boolean),plan=val('reviewPlan')||'【待补充】请填写业务/产品计划、季度里程碑和交付物。',kpi=val('reviewKpi')||'【待补充】请确认个人 KPI 目标、测算依据、口径及季度节点。',resource=val('reviewResource')||'【待补充】请列明人手、权限、预算或跨部门支持及需要时间。',summary=val('reviewSummary')||'【待补充】请结合业务情况写明年度结论、主要差距与延续做法。';
    const monthNames=s.months.length?s.months.join('、'):'无';
    const top=s.products.slice(0,3).map(x=>x.key+'（销售'+money(x.sale)+'，净利'+money(x.net)+'）').join('；')||'暂无 SKU 汇总';
    const best=[...s.byMonth].sort((a,b)=>b.margin-a.margin)[0],worst=[...s.byMonth].sort((a,b)=>a.margin-b.margin)[0];
    const strat=n=>strategy[n-1]||'【待补充】请写承接任务、完成度、证据、验收人和2027动作。';
    const dept=val('reviewPptDept')||'【待填写】',person=val('reviewPptPerson')||'【待填写】',date=val('reviewPptDate')||'2026年12月';
    return{
      1:{1:'汇报部门：'+dept+'   汇报人：'+person+'   日期：'+date},
      2:{0:'2026经营复盘与2027工作计划',16:'报告结论与填写说明',5:'已载入月份：'+monthNames+'。销售额'+money(s.sale)+'，净毛利额'+money(s.net)+'，净毛利率'+pct(s.margin)+'。',9:'八大战略仅保留业务员相关承接情况；未提供任务、里程碑与验收记录的项目标为待补充。',13:'2027计划：'+plan,17:summary},
      4:{4:'年度经营数据',5:'覆盖月份：'+monthNames+'；报表按人民币汇总。',6:'核心结果',8:'销售额 '+money(s.sale)+'；净毛利额 '+money(s.net),10:'净毛利率 '+pct(s.margin)+'；广告占比 '+pct(s.adRate)+'；退款率 '+pct(s.refundRate),12:'未提供年度目标及上年同期基准，暂不计算达成率和同比。'},
      5:{0:'重点经营指标：月度变化与产品贡献',1:'按已载入的单月报表汇总，金额单位为人民币',4:'月报覆盖',5:monthNames+'（共'+s.months.length+'个月）',6:'月度表现',7:'净毛利率最高月',8:best?best.month+' '+pct(best.margin):'暂无',9:'净毛利率最低月',10:worst?worst.month+' '+pct(worst.margin):'暂无',11:'销售额前三产品',12:top,13:'销售额合计'+money(s.sale)+'；净毛利额合计'+money(s.net)+'；净毛利率按净毛利额÷销售额计算。'},
      6:{0:'问题与差距：数据线索及业务原因',1:'报表异常是复盘线索，原因须由业务员核实',4:'自动识别的数据线索',5:signals.join('；'),6:'业务问题与原因',8:issues[0],10:issues[1],12:issues[2]},
      7:{0:'改善行动：责任人与验收标准',1:'将已确认的原因转成可执行、可验收的动作',4:'对应问题的改善动作',5:'负责人、完成时间及验收标准请在下方行动项中补全。',6:'行动计划',8:actions[0],10:actions[1],12:actions[2]},
      8:{0:'2026 小结：经营结果与待改善事项',3:'年度复盘结论',4:summary,5:'数据结论',7:'销售额'+money(s.sale)+'，净毛利额'+money(s.net)+'，综合净毛利率'+pct(s.margin)+'。',9:'后续衔接',11:'将已确认的问题与改善动作对应到相关战略及2027计划；原因、目标及资源申请以业务确认为准。'},
      10:{0:'八大战略回顾：按业务承接情况填写',3:'承接与完成度',4:strategy.length?'已填写'+strategy.length+'条战略记录；逐条核对责任范围、完成度及验收证据。':'【待业务员补充】说明承接的战略、任务进度、差距原因、验收人与2027动作。',5:'数据与相关事项',7:'财务报表仅支持经营结果观察，不能替代战略任务的完成证明。',9:'业务关联',11:'结合产品结构、淡季表现、利润、广告和退款等数据核对相关事项。'},
      11:{3:'战略承接记录',4:'按销售业务相关范围核对任务与结果',5:'仅填写本人/部门承接事项；不涉及项注明原因。',11:strat(1),17:strat(2),23:strat(3),29:strat(4)},
      12:{3:'战略承接记录',4:'按责任范围核对后四项战略的进度与证据',5:'战略进度、验收结论及明年动作由责任部门确认。',11:strat(5),17:strat(6),23:strat(7),29:strat(8)},
      14:{3:'2027目标与计划总览',4:'年度规划应承接已确认的问题与部门目标。',5:'规划摘要',8:'个人 KPI：'+kpi,10:'业务重点工作：'+plan,12:'季度节点、正式目标与资源支持待主管确认。'},
      15:{3:'部门 KPI 目标与测算依据',4:'【待主管提供】部门 2027 KPI、目标值、口径和审批基准。',5:'个人可提供的历史经营基线',7:'2026 年月报合计：销售额'+money(s.sale)+'；净毛利额'+money(s.net)+'；综合净毛利率'+pct(s.margin)+'。',9:'【待补充】目标测算依据、责任人、取数位置及季度交付。',11:'最终目标以经管会审议和管理层审批为准。'},
      16:{0:'个人年度 KPI 计划：承接关系与衡量方式',1:'个人目标由本人填写，并与部门目标核对',4:'个人 KPI',5:kpi,6:'目标衡量与季度复盘',8:'历史参考：销售额'+money(s.sale)+'；净毛利额'+money(s.net)+'；净毛利率'+pct(s.margin)+'。',10:'【待补充】季度回顾节奏、验收人及所需支持。'},
      17:{0:'2027重点工作：按季度落实到人',1:'业务重点计划及可验收交付物',4:'年度工作计划',5:plan,6:'执行安排',8:'项目应关联本年度问题或目标，并列出负责人、季度节点和交付物。',10:'【待主管确认】目标值及与部门计划的承接关系。'},
      18:{0:'业务与产品规划参考：销售额 '+money(s.sale)+'；净毛利额 '+money(s.net)+'；退款金额 '+money(s.refund)+'。请结合产品贡献补充2027计划。'},
      19:{4:'部门规划',5:'【待责任部门确认】本岗位不自行推定机制、流程或文控进度。',6:'需要补充的信息',8:'【待补充】是否涉及本岗位、交付文件、负责人和完成日期。',10:'如不涉及，请注明不适用及原因。',12:'验收人与审批口径由责任部门确认。'},
      20:{4:'AI 应用计划',5:'【待填写】如暂无适用场景，填写“无”。',6:'评估内容',8:'【待补充】具体应用场景、替代/提效环节、上线时间与投入。',10:'【待补充】节省工时、差错率或响应时长等验收指标。'},
      21:{4:'其他专项与重点工作',5:'【待补充】按岗位职责填写；无专项时标注“无”。',6:'计划安排',8:'事项、目标、负责人、季度节点与交付物待业务确认。',10:'跨部门事项需写明牵头与配合关系。',12:'成果提交时间按公司通知执行。'},
      22:{4:'项目拆解与季度里程碑',5:plan,6:'季度交付',8:'每项里程碑需能验收，并标注负责人、交付物和协同部门。',10:'季度目标与节点待部门计划确认。',12:'交付物需与问题清单、行动计划和资源需求对应。'},
      23:{4:'资源需求',5:resource,6:'对应目标与支持方式',8:'资源需求应对应具体目标、指标和项目；没有需求时请填写“无”。',10:'如需支持，注明涉及部门、时间窗口和预期产出。',12:'缺少的资源与升级路径由业务主管确认。'},
      24:{1:'2026经营复盘 · 八大战略回顾 · 2027个人计划',3:'2026经营结果：销售额'+money(s.sale)+'；净毛利额'+money(s.net)+'；净毛利率'+pct(s.margin)+'。',5:'战略承接内容以已填写记录为准；空缺项仍需业务部门核实。',7:'2027计划：'+plan,8:'未提供的目标、同比基准、问题原因、责任人、验收标准及资源需求均保留为待补充，不由报表数据推断。'}
    };
  }
  async function generate(){
    const btn=$id('reviewPptGenerate');btn.disabled=true;status.textContent='正在整理报表数据并生成 PPT…';
    try{
      if(!window.JSZip)throw new Error('PPT 组件尚未加载，请刷新页面后重试。');
      const s=summarize();let input=templateFile;
      if(!input){const r=await fetch('./2026年底复盘PPT模板.pptx');if(!r.ok)throw new Error('请先上传 PPTX 模板，或点击“使用内置模板”。');input=await r.blob()}
      const zip=await JSZip.loadAsync(input),map=contentMap(s),parser=new DOMParser(),serializer=new XMLSerializer();
      for(const [slideId,changes] of Object.entries(map)){
        const path='ppt/slides/slide'+slideId+'.xml',file=zip.file(path);if(!file)continue;
        const xml=await file.async('string'),doc=parser.parseFromString(xml,'application/xml');
        if(doc.getElementsByTagName('parsererror').length)throw new Error('模板第'+slideId+'页无法解析。');
        const shapes=[...doc.getElementsByTagNameNS(P,'sp')];
        for(const [idx,text] of Object.entries(changes)){const shape=shapes[Number(idx)];if(shape)setShapeText(shape,text)}
        zip.file(path,serializer.serializeToString(doc));
      }
      const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='2026年度复盘暨2027规划_'+new Date().toISOString().slice(0,10)+'.pptx';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
      status.textContent='已生成 PPTX。报表数字已填入模板；“待补充”项请在 PowerPoint 中核实完善。建议打开后检查文字换行和内容完整性。';
    }catch(e){console.error('Review PPT generation failed',e);status.textContent='生成失败：'+String(e&&e.message||e)}finally{btn.disabled=false}
  }
  $id('reviewPptGenerate').addEventListener('click',generate);
})();
