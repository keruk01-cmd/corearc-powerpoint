// Reproducible library assets. npm install --prefix .dev-assets, then node scripts/build-assets.cjs
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const sharp = require('../.dev-assets/node_modules/sharp');
const root = path.resolve(__dirname, '../BYX_PowerPoint_Tools/assets');
const modules = path.resolve(__dirname, '../.dev-assets/node_modules');
const catalog = [];
function write(file, content) { fs.mkdirSync(path.dirname(file), {recursive:true}); fs.writeFileSync(file, content); }
const svg = body => `<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="0 0 256 256"><g stroke="#193B3B" stroke-width="7" stroke-linecap="round" stroke-linejoin="round" fill="none">${body}</g></svg>`;
async function asset(category, name, source, keywords, width=384) {
  const relative = `${category}/${name}.png`;
  const xml = source.replaceAll('currentColor','#193B3B');
  write(path.join(root, '.sources', category, name+'.svg'), xml);
  write(path.join(root, relative), await sharp(Buffer.from(xml)).resize({width}).png().toBuffer());
  write(path.join(root, relative+'.keywords.txt'), keywords);
  catalog.push({file:relative, name, category, keywords});
}
async function main() {
  const common = [
    ['arrow-up','위쪽 화살표','위 상향 up'],['arrow-down','아래쪽 화살표','아래 하향 down'],
    ['arrow-left','왼쪽 화살표','왼쪽 left'],['arrow-right','오른쪽 화살표','오른쪽 right'],
    ['check','체크','확인 완료 check'],['x','닫기','취소 삭제 close'],['plus','추가','더하기 plus'],['minus','빼기','축소 minus'],
    ['search','검색','찾기 search'],['info','안내 정보','인포 인포메이션 information 안내'],['map-pin','위치','장소 핀 location'],
    ['users','사람들','사용자 회의 meeting 사람 인원'],['home','주택','집 주거 home house'],['building','건물','건축 building'],
    ['coffee','카페','커피 휴게 cafe coffee'],['car','자동차','주차 주차장 car parking'],['bike','자전거','자전거보관 bicycle bike'],
    ['bus','버스','대중교통 bus'],['train','철도','역 기차 train'],['plane','공항','비행기 airport plane'],
    ['sun','태양','햇빛 일조 sun'],['moon','밤','야간 moon'],['cloud','구름','날씨 cloud'],
    ['compass','나침반','방위 방향 compass north'],['eye','시선','뷰 조망 view eye'],['camera','카메라','촬영 camera'],
    ['phone','전화','연락 phone'],['mail','메일','이메일 mail'],['calendar','일정','날짜 calendar'],['clock','시간','시계 clock'],
    ['wifi','와이파이','인터넷 wifi'],['lock','잠금','보안 lock'],['key','열쇠','출입 key'],
    ['star','별','강조 즐겨찾기 star'],['heart','하트','관심 heart'],['flag','깃발','표식 flag'],
    ['leaf','식물','조경 친환경 leaf'],['tree-pine','나무','조경 숲 tree'],['droplet','물','수경 물방울 water'],
    ['flame','불','화재 flame'],['utensils','식당','식사 레스토랑 restaurant'],['bed','숙박','침실 호텔 hotel bedroom'],
    ['book-open','도서관','책 library'],['graduation-cap','교육','학교 school education'],['hospital','병원','의료 hospital'],
    ['shopping-cart','상점','쇼핑 판매 retail shopping'],['dumbbell','체육','헬스 운동 gym'],['ticket','문화','공연 문화시설 culture'],
    ['trash','쓰레기통','폐기물 trash'],['recycle','재활용','분리수거 recycle'],['accessibility','접근성','무장애 장애인 accessibility']
  ];
  for (const [id,name,words] of common) {
    let file=path.join(modules,'lucide-static/icons',id+'.svg');
    if (!fs.existsSync(file) && id==='train') file=path.join(modules,'lucide-static/icons/train-front.svg');
    if (!fs.existsSync(file)) throw Error('Missing Lucide '+id);
    await asset('기본 아이콘/Lucide',name,fs.readFileSync(file,'utf8'),`${words} ${id} Lucide`);
  }
  const facilities = [
    ['users-group','회의실','회의 미팅 meeting conference'],['parking','주차장','주차 parking'],['stairs','계단','stairs stair'],
    ['smoking','흡연구역','흡연 smoking'],['smoking-no','금연','금연 no smoking'],['elevator','엘리베이터','승강기 elevator lift'],
    ['coffee','카페','커피 cafe coffee'],['emergency-bed','응급실','응급 의료 emergency'],['door-exit','비상구','피난 출구 exit escape'],
    ['door-enter','입구','출입 entrance entry'],['armchair','로비','휴게 대기 라운지 lobby lounge'],['info-circle','인포메이션','안내 인포 정보 information reception'],
    ['man','남자 화장실','남성 화장실 toilet restroom men'],['woman','여자 화장실','여성 화장실 toilet restroom women'],
    ['disabled','무장애 시설','장애인 휠체어 accessible wheelchair'],['baby-carriage','유아 시설','유모차 baby nursery'],
    ['baby-bottle','수유실','수유 육아 nursing'],['tools-kitchen-2','식당','식사 restaurant dining'],['building-store','판매시설','상가 매장 shop retail'],
    ['books','도서관','독서 책 library'],['school','학교','교육 school'],['building-hospital','병원','의료 hospital'],
    ['building-bank','은행','금융 bank'],['swimming','수영장','수영 pool'],['barbell','체육시설','운동 gym fitness'],
    ['ball-football','운동장','축구 운동장 sports'],['plant','조경','녹지 정원 landscape garden'],['trees','공원','숲 공원 park'],
    ['dog','반려동물','애견 pet'],['bus-stop','버스 정류장','대중교통 bus stop'],['charging-pile','전기차 충전','충전소 ev charging'],
    ['bike','자전거 보관소','자전거 bicycle'],['building-warehouse','창고','물류 보관 storage warehouse'],['air-conditioning','기계실','설비 냉난방 mechanical hvac'],
    ['bolt','전기실','전력 electricity'],['server','서버실','통신 데이터 server'],['wash','세탁실','세탁 laundry'],
    ['bath','목욕·샤워실','목욕 샤워 shower bath'],['bed','숙박시설','호텔 침실 hotel bedroom'],['palette','전시시설','미술 전시 exhibition gallery']
  ];
  for (const [id,name,words] of facilities) {
    const file=path.join(modules,'@tabler/icons/icons/outline',id+'.svg');
    if (!fs.existsSync(file)) throw Error('Missing Tabler '+id);
    await asset('건축 프로그램/Tabler',name,fs.readFileSync(file,'utf8'),`${words} ${id} Tabler`);
  }
  await asset('건축 프로그램/COREARC','기계식 주차장',svg('<path d="M32 224V32h192v192M32 128h192M128 32v192"/><path d="M48 104V84l12-24h40l12 24v20zm0-20h64M144 200v-20l12-24h40l12 24v20zm0-20h64"/><path d="M54 104v8m52-8v8m44 88v8m52-8v8"/>'),'기계식 주차 타워 자동 주차 mechanical parking automated stack');
  for (let style=0;style<6;style++) {
    const rings=style%2===0?'<circle cx="128" cy="140" r="83"/>':'';
    const cross=style>=2?'<path d="M25 140h206M128 37v186" stroke-width="2"/>':'';
    const arrow=style<4?'<path d="M128 49L88 199l40-32 40 32z" fill="#193B3B"/><path d="M128 49v118l40 32z" fill="white" stroke-width="2"/>':'<path d="M128 210V65m-33 40 33-40 33 40"/>';
    await asset('방위·뷰 방향/COREARC',`방위표 ${style+1}`,svg(rings+cross+arrow+'<text x="128" y="28" text-anchor="middle" font-size="26" stroke="none" fill="#193B3B" font-family="Arial">N</text>'),'방위표 북쪽 north compass orientation');
  }
  for (const angle of [0,45,90,135,180,225,270,315]) {
    await asset('방위·뷰 방향/COREARC',`뷰 방향 ${angle}도`,svg(`<g transform="rotate(${angle} 128 128)"><path d="M128 128L45 32Q128 4 211 32z" fill="#D9E8E3" stroke-width="2"/><circle cx="128" cy="128" r="10" fill="#193B3B"/><path d="M128 201v-65"/><path d="M111 155l17-20 17 20"/></g>`),`뷰 방향 조망 시선 view direction ${angle}`);
  }
  for (let n=1;n<=12;n++) {
    await asset('강조·버튼/COREARC',`번호 배지 ${String(n).padStart(2,'0')}`,svg(`<circle cx="128" cy="128" r="96" fill="#193B3B"/><text x="128" y="153" font-size="82" font-family="Arial" text-anchor="middle" stroke="none" fill="white">${String(n).padStart(2,'0')}</text>`),'번호 순서 강조 배지 badge number');
  }
  for (const [name,color] of [['민트','#D8ECE4'],['코랄','#F3D5C8'],['노랑','#F5E49A'],['하늘','#C9E0F2']]) {
    await asset('강조·버튼/COREARC',`${name} 강조 버튼`,svg(`<rect x="16" y="80" width="224" height="96" rx="24" fill="${color}"/><path d="M164 128h48m-18-18 18 18-18 18"/>`),'강조 버튼 button callout highlight');
    await asset('강조·버튼/COREARC',`${name} 강조 마커`,svg(`<path d="M25 103q95-18 200-5v70q-100-10-200 5z" fill="${color}" stroke="none"/>`),'강조 표시 마커 highlight marker');
  }
  for (const angle of [0,45,90,180,270]) {
    await asset('태양·향/COREARC',`일조 방향 ${angle}도`,svg(`<g transform="rotate(${angle} 128 128)"><circle cx="128" cy="72" r="26" fill="#F5E49A"/><path d="M128 24v10m0 76v10M80 72h10m76 0h10M94 38l8 8m52 52 8 8M94 106l8-8m52-52 8-8M128 143v74m-20-20 20 20 20-20"/></g>`),'태양 일조 햇빛 향 sun sunlight orientation direction');
  }
  for (const [dir,label] of [['N','북향'],['E','동향'],['S','남향'],['W','서향']]) {
    await asset('태양·향/COREARC',label,svg(`<rect x="65" y="60" width="126" height="150"/><path d="M95 90h66m-66 30h66m-66 30h66"/><text x="128" y="37" text-anchor="middle" font-size="30" font-family="Arial" stroke="none" fill="#193B3B">${dir}</text>`),`건물 향 ${label} orientation ${dir}`);
  }
  // Original geometric cover artwork, 16:9. No external photograph rights required.
  for (let style=0;style<6;style++) {
    const palettes=[['#F2F1EB','#75867D'],['#162C35','#7A9B9E'],['#EEDFD3','#B3785D'],['#E7ECEE','#7C919E'],['#EAE6D8','#9C9477'],['#182C29','#6C978A']];
    const [bg,ink]=palettes[style]; let body=`<rect width="1920" height="1080" fill="${bg}"/>`;
    for(let n=0;n<22;n++){ const x=1050+n*29,y=160+n*12; body+=`<path d="M${x} 1080V${y}l${380-n*6} ${-80+n*2}V1080M${x} ${y}l-210 170v740" fill="none" stroke="${ink}" opacity="${.18+n*.025}" stroke-width="2"/>`; }
    body+=`<path d="M100 910h660" stroke="${ink}" stroke-width="2"/>`;
    await asset('PPT 표지/COREARC',`건축 라인 표지 ${style+1}`,`<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">${body}</svg>`,'건축 표지 커버 배경 architecture cover background 16:9',1920);
  }
  write(path.join(root,'.licenses','Lucide-LICENSE.txt'),fs.readFileSync(path.join(modules,'lucide-static/LICENSE')));
  write(path.join(root,'.licenses','Tabler-LICENSE.txt'),fs.readFileSync(path.join(modules,'@tabler/icons/LICENSE')));
  write(path.join(root,'.licenses','SOURCES.txt'),'Lucide 1.85.0: https://lucide.dev/license\nTabler Icons 3.55.0: https://tabler.io/license\nOriginal COREARC geometry and cover artwork: created for this project; use and modification permitted.\nPNG renders use dark teal strokes. Original SVGs are in .sources.\n');
  write(path.join(root,'.catalog.json'),JSON.stringify(catalog,null,2));
  const files=[];
  function walk(dir){for(const e of fs.readdirSync(dir,{withFileTypes:true})){const f=path.join(dir,e.name);if(e.isDirectory())walk(f);else if(e.name!=='.manifest.json')files.push({path:path.relative(root,f).replaceAll('\\','/'),sha256:crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex')});}}
  walk(root); write(path.join(root,'.manifest.json'),JSON.stringify({version:1,assets:catalog.length,files},null,2));
  console.log(`Built ${catalog.length} assets, ${files.length} payload files.`);
}
main().catch(e=>{console.error(e);process.exitCode=1;});
