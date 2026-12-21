'use strict';
const data=[
[1,1,1],[1,1,1],[1,1,1],[1,1,0],[1,0,1],[1,0,0],[0,1,0],[0,0,1],[0,0,0],[null,0,0]
];
const definitions=[
{question:'هل بتواجه نقص بفرص التطبيق العملي؟',tag:'حاجة',result:'ذكروا نقص بفرص التطبيق العملي'},
{question:'هل كلفة التدريب عائق بالنسبة إلك؟',tag:'عائق',result:'ذكروا إن كلفة التدريب عائق'},
{question:'هل بتهتم بورشات برمجة تطبيقية؟',tag:'اهتمام',result:'أبدوا اهتمام بورشات البرمجة؛ الاهتمام ما بيثبت وجود نقص'}
];
function analyse(rows, defs){
  return defs.map((d,i)=>{const a=rows.map(r=>r[i]).filter(v=>v===0||v===1);const yes=a.filter(v=>v===1).length;return {...d,index:i,yes,n:a.length,pc:a.length?100*yes/a.length:0,missing:rows.length-a.length};});
}
if(typeof module!=='undefined')module.exports={analyse,data,definitions};
if(typeof document!=='undefined'){
const result=analyse(data,definitions);
const base=[true,true,false];
const evidence=document.querySelector('#evidence'), draft=document.querySelector('#draft-text'),status=document.querySelector('#status'), count=document.querySelector('#selection'), copy=document.querySelector('#copy');
const nf=new Intl.NumberFormat('ar-SY',{maximumFractionDigits:1,minimumFractionDigits:0});
const num=k=>nf.format(k);let dirty=false;
for(const item of result){
 const block=document.createElement('div');block.className='evidence';
 const label=document.createElement('label');label.className='evlabel';
 const box=document.createElement('input');box.type='checkbox';box.dataset.index=item.index;box.checked=base[item.index];
 const title=document.createElement('strong');title.textContent=item.question;label.append(box,title);block.append(label);
 const meta=document.createElement('div');meta.className='row';const tag=document.createElement('span');tag.textContent=item.tag+(item.missing?' · '+num(item.missing)+' بلا إجابة':'');const fraction=document.createElement('strong');fraction.textContent=num(item.yes)+' من '+num(item.n)+' ('+num(item.pc)+'٪)';meta.append(tag,fraction);block.append(meta);
 const bar=document.createElement('div');bar.className='track';bar.setAttribute('aria-hidden','true');const fill=document.createElement('div');fill.className='fill';fill.style.width=item.pc+'%';bar.append(fill);block.append(bar);evidence.append(block);
}
const boxes=Array.from(evidence.querySelectorAll('input'));
function regenerate(){
 const selected=result.filter((_,i)=>boxes[i].checked);
 count.textContent='الأدلّة المختارة: '+num(selected.length);
 draft.value=selected.length?[
 'مسودة تجريبية · بيانات اصطناعية',
 '',
 'المبادرة: ورشات تطبيقية للمهارات الرقمية',
 '',
 'شو بتبيّن الإجابات المختارة؟',
 ...selected.map(d=>'• س'+num(d.index+1)+': '+num(d.yes)+' من '+num(d.n)+' ('+num(d.pc)+'٪) '+d.result+'.'),
 '',
 'استجابة مقترحة للنقاش مع الفريق:',
 'تجربة ورشة تطبيقية قصيرة، ومراجعة حضور المشاركين وملاحظاتهم قبل توسيع البرنامج.',
 '',
 'ملاحظة: الأرقام للعرض فقط. ما فينا نعمّمها أو نستنتج علاقة سببية منها.'
 ].join('\n'):'اختَر دليل واحد على الأقل لتظهر المسودة.';
 copy.disabled=!selected.length;dirty=false;
}
evidence.addEventListener('change',e=>{if(dirty&&!window.confirm('تغيير الأدلة رح يعيد توليد المسودة ويمسح تعديلات النص. تكمّل؟')){e.target.checked=!e.target.checked;return;}regenerate();status.textContent='تحدّثت المسودة حسب الأدلّة المختارة.';});
draft.addEventListener('input',()=>{dirty=true;status.textContent='';});
document.querySelector('#reset').addEventListener('click',()=>{if(dirty&&!window.confirm('ترجع للمثال الأول وتمسح تعديلات المسودة؟'))return;boxes.forEach((b,i)=>b.checked=base[i]);regenerate();status.textContent='رجع المثال الأول.';});
copy.addEventListener('click',async()=>{try{await navigator.clipboard.writeText(draft.value);status.textContent='تم نسخ المسودة.';}catch{draft.focus();draft.select();status.textContent='النص محدّد، فيك تنسخه يدوياً.';}});
document.querySelector('#total').textContent=num(data.length);regenerate();
}