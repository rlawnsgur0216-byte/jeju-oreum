/* 로컬 테스트 서버 (의존 패키지 없음, 내 컴퓨터에서만 열림)
   - 화면 파일을 http://localhost:8787 로 보여 줍니다.
   - POST /recommend, POST /chat(오름 도우미 챗봇, body 에 kind:'chat') 요청을 queue 폴더의 inbox 에 파일로 넣고, outbox 에 답 파일이 생기길 기다렸다가 돌려줍니다.
   - 답 파일은 'AI 역할을 맡은 하위 에이전트'가 씁니다. (docs/AI연결구조.md)
   실행: node tools/test-server.js <queue 폴더>  */
const http=require('http'),fs=require('fs'),path=require('path');
const ROOT=path.resolve(__dirname,'..'),PORT=+process.env.PORT||8787,WAIT_MS=150000;
const QUEUE=path.resolve(process.argv[2]||path.join(ROOT,'.queue'));
const IN=path.join(QUEUE,'inbox'),OUT=path.join(QUEUE,'outbox');
fs.mkdirSync(IN,{recursive:true});fs.mkdirSync(OUT,{recursive:true});
const MIME={'.html':'text/html; charset=utf-8','.js':'text/javascript; charset=utf-8','.json':'application/json; charset=utf-8','.md':'text/markdown; charset=utf-8','.css':'text/css'};
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
let n=0;
http.createServer(async(req,res)=>{
  const url=decodeURIComponent(req.url.split('?')[0]);
  if(req.method==='POST'&&(url==='/recommend'||url==='/chat')){
    let body='';for await(const c of req)body+=c;
    const id=Date.now()+'-'+(++n),f=id+'.json';
    try{JSON.parse(body)}catch(e){res.writeHead(400);return res.end('bad json')}
    fs.writeFileSync(path.join(IN,f),body);
    console.log('요청 받음',id);
    const t0=Date.now(),outf=path.join(OUT,f);
    while(Date.now()-t0<WAIT_MS){
      if(fs.existsSync(outf)){
        const txt=fs.readFileSync(outf,'utf-8');fs.unlinkSync(outf);
        console.log('답 보냄',id,Math.round((Date.now()-t0)/1000)+'초');
        res.writeHead(200,{'Content-Type':'application/json; charset=utf-8'});return res.end(txt);
      }
      await sleep(400);
    }
    try{fs.unlinkSync(path.join(IN,f))}catch(e){}
    console.log('시간 초과',id);res.writeHead(504);return res.end('no answer');
  }
  if(req.method!=='GET'){res.writeHead(405);return res.end()}
  /* 정적 파일: 프로젝트 폴더 안만, 점(.)으로 시작하는 폴더와 queue 는 막음 */
  let rel=url==='/'?'/index.html':url;
  const file=path.normalize(path.join(ROOT,rel));
  if(!file.startsWith(ROOT+path.sep)||/(^|[\\/])\./.test(path.relative(ROOT,file))||!fs.existsSync(file)||!fs.statSync(file).isFile()){res.writeHead(404);return res.end('not found')}
  res.writeHead(200,{'Content-Type':MIME[path.extname(file)]||'application/octet-stream','Cache-Control':'no-store'});
  fs.createReadStream(file).pipe(res);
}).listen(PORT,'127.0.0.1',()=>console.log('테스트 서버: http://localhost:'+PORT+'  (queue: '+QUEUE+')'));
