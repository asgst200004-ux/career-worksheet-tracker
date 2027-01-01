// 실행: node 개발용/make_preview.js → 미리보기.html (가상 자료, 구글 연결 없음)
const fs=require('fs'),path=require('path'),m=require('./mock')(),c=m.ctx;
c.setup();c.fillDemo();
const codes=m.sheet('담임코드').v.slice(1),all=codes.find(r=>r[0]==='전체')[3],P={};
const J=JSON.stringify;
for(const g of [1,2,3]){P[g+'-0']=c.getDashboard(all,g,0);for(let k=1;k<=10;k++)P[g+'-'+k]=c.getDashboard(all,g,k)}
const stub=`<script>
var P=${J(P).replace(/</g,'\\u003c')};
window.google={script:{get run(){var ok;return{withSuccessHandler:function(f){ok=f;return this},withFailureHandler:function(){return this},getDashboard:function(code,g,c){setTimeout(function(){
var k=code.toUpperCase().replace(/[^A-Z0-9]/g,'');
if(k==='DEMO0103')ok({admin:false,teacher:'',now:P['1-3'].now,view:P['1-3'].view});
else if(k==='DEMO0000')ok(P[(g||1)+'-'+(c||0)]);
else ok({error:'미리보기 코드는 DEMO-0103(담임) 또는 DEMO-0000(진로교사)입니다.'})},150)}}}}};
</script>`;
let h=fs.readFileSync(path.join(__dirname,'../index.html'),'utf8');
h=h.replace('<base target="_top">','<meta name="viewport" content="width=device-width, initial-scale=1"><title>진로행사 현황판 미리보기</title>'+ '').replace('<form id="login">',()=>stub+'\n<form id="login">')
 .replace('<div class="err" id="loginErr"','<p style="margin:16px 0 0">미리보기입니다. 학생 이름과 소감문은 모두 가상입니다.<br>담임 화면: <b>DEMO-0103</b><br>진로교사 화면: <b>DEMO-0000</b></p>\n  <div class="err" id="loginErr"');
fs.writeFileSync(path.join(__dirname,'../미리보기.html'),h);
