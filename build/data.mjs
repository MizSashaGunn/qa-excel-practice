// The same made-up call-centre data as the QA SQL Lab.
// It uses the same seeded random generator, in the same order, so every number matches the lab exactly.

function rng(seed){return function(){seed|=0;seed=seed+0x6D2B79F5|0;let t=Math.imul(seed^seed>>>15,1|seed);t=t+Math.imul(t^t>>>7,61|t)^t;return((t^t>>>14)>>>0)/4294967296;};}
const TEAMS=['Team A','Team B','Team C'],TENURE=['Under 90 days','90 days to 1 year','Over 1 year'];
const TYPES=[['Billing question',.84,420],['Payment issue',.70,480],['Plan change',.86,390],['Technical',.76,720]];

export function buildData(){
  const r=rng(20260831),agents=[],calls=[];
  for(let i=0;i<30;i++)agents.push({agent_id:'A'+(101+i),team:TEAMS[i%3],tenure_band:TENURE[i<7?0:i<17?1:2]});
  const start=new Date(Date.UTC(2026,7,31));let id=1001;
  for(let w=1;w<=12;w++)for(let k=0;k<60;k++){
    const a=agents[Math.floor(r()*agents.length)],t=TYPES[Math.floor(r()*TYPES.length)];
    const d=new Date(start.getTime()+((w-1)*7+Math.floor(r()*5))*864e5).toISOString().slice(0,10);
    const secs=Math.max(90,Math.round(t[2]+(r()+r()+r()-1.5)*t[2]*0.6));
    const p=t[1]+(a.tenure_band===TENURE[0]?-0.12:a.tenure_band===TENURE[2]?0.05:0)-(w>=9?0.09:0);
    const res=r()<p?1:0,emp=r()<0.87?1:0,hold=r()<0.85?1:0,acc=r()<0.92?1:0,comp=r()<0.96?1:0;
    const evaluator='E'+(1+Math.floor(r()*4));
    let csat=null;
    if(r()<0.55){const base=res?4.3:2.6;csat=Math.min(5,Math.max(1,Math.round(base+(r()+r()-1)*1.6)));}
    calls.push({call_id:id,call_date:d,week:w,agent_id:a.agent_id,call_type:t[0],handle_secs:secs,resolved:res,empathy:emp,hold_updates:hold,accuracy:acc,compliance:comp,evaluator_id:evaluator,csat});
    id++;
  }
  return {agents,calls};
}
