// Complete upstream outline packs; sources are pinned in .dev-assets/package.json.
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const sharp = require('../.dev-assets/node_modules/sharp');
const root = path.resolve(__dirname, '../BYX_PowerPoint_Tools/assets-v2');
const packs = [
  {style:'tabler', name:'Tabler', pkg:'@tabler/icons', version:'3.55.0', dir:'icons/outline', url:'https://github.com/tabler/tabler-icons'},
  {style:'lucide', name:'Lucide', pkg:'lucide-static', version:'1.85.0', dir:'icons', url:'https://github.com/lucide-icons/lucide'}
];
// Korean label | Tabler SVG | Lucide SVG | search synonyms. '-' omits a
// concept that the corresponding upstream pack does not actually provide.
const groups = {
 '건축·공간': `건물|building|building|건축 입면 building
건물군|buildings|building-complex|단지 건물군 complex
고층빌딩|building-skyscraper|building-2|고층 오피스 타워
아파트|building-community|building-2|공동주택 주거 apartment
주택|home|house|집 주거 단독주택 home
전원주택|building-cottage|house|전원 별장 빌라 cottage
주거단지|building-estate|houses|다세대주택 연립주택 주택단지
창고|building-warehouse|warehouse|물류 보관 storage
공장|building-factory-2|factory|산업 제조 factory
교량|building-bridge-2|-|다리 bridge
아치|building-arch|-|아치 게이트 arch
계단|stairs|stairs-arrow-up-right|층계 stair
승강기|elevator|elevator|엘리베이터 lift
출입문|door|door-closed|문 입구 출구 entrance
열린문|door-enter|door-open|출입 현관 entrance
울타리|fence|fence|경계 담장 fence
의자|armchair|armchair|좌석 seat
소파|sofa|sofa|로비 라운지 휴게 lounge
침대|bed|bed-double|침실 숙박 bed
욕조|bath|bath|목욕 욕실 욕조 spa 사우나 찜질방 목욕탕
조명|lamp|lamp|램프 실내 lighting
책상램프|lamp-2|lamp-desk|책상 조명 desk
냉장고|fridge|refrigerator|주방 가전 kitchen
세탁기|wash-machine|washing-machine|세탁실 laundry
창문|window|panels-top-left|창호 창문 window
평면배치|layout-2|layout-dashboard|평면 레이아웃 layout
격자|grid-dots|grid-3x3|구조 그리드 grid
레이어|layers-intersect|layers|중첩 층 layer
입체|cube|box|모형 매스 mass
치수|ruler-measure|ruler|척도 치수 측정 dimension
직각자|ruler-2|ruler-dimension-line|설계 측정 drafting`,
 '건축 프로그램·교육': `학교|school|school|교육 중학교 고등학교 school
도서관|books|library-big|도서 책 library
대학교|building-bank|graduation-cap|대학 교육 university
어린이집|baby-carriage|baby|유아 유치원 보육 육아 nursery
독서|book|book-open|책 독서 reading
연필|pencil|pencil|학습 쓰기 drawing`,
 '건축 프로그램·상업': `상점|building-store|store|판매시설 소매점 상가 매장 shop
쇼핑|shopping-bag|shopping-bag|소품점 쇼핑몰 백화점 shopping
카트|shopping-cart|shopping-cart|판매 유통 마트 cart
카페|coffee|coffee|커피 cafe
식당|tools-kitchen-2|utensils|음식점 레스토랑 restaurant
조리|chef-hat|chef-hat|주방 요리 kitchen
패션매장|shirt|shirt|의류 옷 패션 fashion
선물|gift|gift|선물 소품 gift
호텔|building-pavilion|hotel|숙박 호텔 hotel`,
 '건축 프로그램·업무': `회사|briefcase|briefcase-business|사무실 기업 오피스 office
회의실|users-group|users|회의 미팅 meeting
발표|presentation|presentation|세미나 발표 presentation
모니터|device-desktop|monitor|컴퓨터 업무 desktop
달력|calendar|calendar-days|일정 계획 schedule
시계|clock|clock|시간 time
문서|file-text|file-text|문서 보고서 document`,
 '건축 프로그램·공공': `청사|building-bank|landmark|관공서 은행 행정 시청 구청 public
박물관|building-monument|landmark|전시 역사 museum
전시장|photo|images|전시장 미술관 갤러리 exhibition art
미술|palette|palette|미술 색상 art
공연장|masks-theater|theater|연극 공연 문화 theater
음악|music|music|공연 음악 music
경찰|shield-check|shield-check|보안 경찰서 police
소방|firetruck|fire-extinguisher|소방서 화재 안전 fire
우편|mail|mail|우체국 이메일 mail
병원|building-hospital|hospital|의료 건강 병원 hospital
의료|medical-cross|cross|의료 응급 medical
약국|pill|pill|약 의약 pharmacy`,
 '시설·프로그램': `주차장|parking|square-parking|주차 parking
차고|car-garage|warehouse|기계식 주차장 차고 garage
전기차충전|charging-pile|ev-charger|전기차 충전 charging
화장실|toilet-paper|toilet|화장실 위생 wc restroom
장애인|wheelchair|accessibility|무장애 접근성 휠체어 accessible
금연|smoking-no|cigarette-off|금연 nosmoking
흡연|smoking|cigarette|흡연구역 smoking
비상구|door-exit|log-out|비상구 피난 탈출 exit
안내|info-circle|info|인포메이션 정보 안내 information reception
소화기|fire-extinguisher|fire-extinguisher|소방 화재 fire
보안카메라|device-cctv|cctv|감시 보안 security
수영장|swimming|waves-ladder|수영 체육 pool
운동|barbell|dumbbell|헬스 체육 fitness
공조|air-conditioning|air-vent|기계실 설비 환기 hvac
전기실|bolt|zap|전력 전기 설비 electric
서버실|server|server|통신 전산실 server
와이파이|wifi|wifi|인터넷 무선 wifi
쓰레기통|trash|trash-2|쓰레기 수거 waste
재활용|recycle|recycle|분리수거 재활용 recycling`,
 '방향·교통': `위치|map-pin|map-pin|위치 장소 location
지도|map|map|지도 map
나침반|compass|compass|방위 북쪽 north
동선|route|route|경로 연결 이동 route
보행|walk|footprints|보행 동선 walk
자전거|bike|bike|자전거 bike
자동차|car|car|차량 자동차 car
버스|bus|bus|대중교통 버스 bus
버스정류장|bus-stop|bus-front|정류장 버스정류장 station
기차|train|train-front|철도 역 기차 train
지하철|train|train-front-tunnel|지하철 도시철도 subway
비행기|plane|plane|항공 공항 airplane
공항|building-airport|plane-takeoff|공항 출발 airport
선박|ship|ship|선박 배 항만 ship
물류차량|truck|truck|화물 물류 truck
왼쪽|arrow-left|arrow-left|방향 화살표 left
오른쪽|arrow-right|arrow-right|방향 화살표 right
위쪽|arrow-up|arrow-up|방향 화살표 up
아래쪽|arrow-down|arrow-down|방향 화살표 down
대각선|arrow-up-right|arrow-up-right|방향 화살표 diagonal
양방향|arrows-left-right|arrow-left-right|연결 양방향 bidirectional
회전|rotate-clockwise|rotate-cw|회전 rotate
이동|arrows-move|move|이동 move`,
 '환경·일조': `태양|sun|sun|일조 햇빛 sunny
달|moon|moon|밤 야간 moon
구름|cloud|cloud|날씨 cloud
비|cloud-rain|cloud-rain|강우 비 rain
바람|wind|wind|풍향 환기 wind
온도|temperature|thermometer|온도 열환경 temperature
물|droplet|droplet|물 수경 수자원 water
파도|ripple|waves|수경 해안 waves
나무|tree|tree-deciduous|공원 조경 tree
숲|christmas-tree|trees|숲 조경 forest
친환경|leaf|leaf|친환경 생태 eco
꽃|flower|flower-2|정원 꽃 조경 garden
산|mountain|mountain|지형 산 landscape
태양광|solar-panel|solar-panel|태양광 에너지 solar
전력|battery-charging|battery-charging|에너지 전력 energy`,
 '일반·UI': `사람|user|user-round|사람 사용자 person
사람들|users|users-round|그룹 사람 people
연락처|phone|phone|전화 연락 phone
검색|search|search|검색 search
설정|settings|settings|설정 settings
편집|edit|square-pen|편집 수정 edit
다운로드|download|download|다운로드 저장 download
업로드|upload|upload|업로드 upload
인쇄|printer|printer|인쇄 print
잠금|lock|lock-keyhole|잠금 보안 lock
잠금해제|lock-open|lock-keyhole-open|잠금 해제 unlock
확인|check|check|확인 완료 check
추가|plus|plus|추가 plus
닫기|x|x|닫기 취소 close
경고|alert-triangle|triangle-alert|경고 주의 warning
깃발|flag|flag|표식 flag
별|star|star|강조 star
관심|heart|heart|관심 좋아요 heart
폴더|folder|folder|폴더 folder
카메라|camera|camera|사진 camera
이미지|photo|image|사진 그림 image
연결|link|link|연결 링크 link
핀|pin|pin|고정 pin
확대|zoom-in|zoom-in|확대 zoom
축소|zoom-out|zoom-out|축소 zoom`
};
const xml = s => s.replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;');
function write(relative, data) {const file=path.join(root,relative);fs.mkdirSync(path.dirname(file),{recursive:true});fs.writeFileSync(file,data);}
async function main() {
  const rows=Object.entries(groups).flatMap(([category,lines])=>lines.split('\n').map(line=>({category,parts:line.split('|')})));
  const missing=[];
  for (const [i,p] of packs.entries()) {
    p.root=path.resolve(__dirname,'../.dev-assets/node_modules',p.pkg);
    const actual=JSON.parse(fs.readFileSync(path.join(p.root,'package.json'))).version;
    if(actual!==p.version)throw new Error(`Expected ${p.pkg} ${p.version}, got ${actual}`);
    for(const row of rows){const id=row.parts[i+1];if(id!=='-' && !fs.existsSync(path.join(p.root,p.dir,id+'.svg')))missing.push(p.name+':'+id);}
  }
  if(missing.length)throw new Error('Missing upstream SVGs: '+missing.join(', '));
  const entries=[];
  for (const [i,p] of packs.entries()) {
    const metadata=JSON.parse(fs.readFileSync(path.join(p.root,i===0?'icons.json':'tags.json'),'utf8'));
    const categories={Animals:'동물',Arrows:'방향·교통',Buildings:'건축·공간',Map:'방향·교통',Vehicles:'방향·교통',Nature:'환경·일조',Weather:'환경·일조',Design:'디자인·도형',Shapes:'디자인·도형',Charts:'차트·데이터',Database:'차트·데이터',Devices:'기기·설비',Electrical:'기기·설비',Computers:'기기·설비',Brand:'브랜드',Food:'음식',Health:'건강·스포츠',Sport:'건강·스포츠',Text:'문자·문서',Letters:'문자·문서',Numbers:'문자·문서',Document:'문자·문서',Communication:'소통·사람',Mood:'소통·사람',Gestures:'소통·사람',Media:'미디어',Photography:'미디어',Development:'개발·시스템',System:'개발·시스템','Version control':'개발·시스템','E-commerce':'쇼핑·금융',Currencies:'쇼핑·금융'};
    const selected=new Set(rows.map(row=>row.parts[i+1]));
    const expanded=rows.slice();
    for(const filename of fs.readdirSync(path.join(p.root,p.dir)).sort()) {
      if(!filename.endsWith('.svg'))continue;
      const id=filename.slice(0,-4);if(selected.has(id))continue;
      // Lucide's directory also contains compatibility aliases: use canonical
      // tagged icons, preserving any curated alias already shipped above.
      if(i===1 && !metadata[id])continue;
      const info=metadata[id],tags=i===0?(info?.tags||[]):(info||[]);
      let category=i===0?(categories[info?.category]||'일반·UI'):'일반·UI';
      const haystack=[id,...tags].join(' ');
      if(i===1)for(const [pattern,value] of [
        [/building|house|warehouse|factory|door|fence|landmark/,'건축·공간'],
        [/arrow|navigation|map|route|car|bus|train|plane|ship|bike/,'방향·교통'],
        [/tree|leaf|flower|sun|moon|cloud|wind|weather|mountain/,'환경·일조'],
        [/chart|database|graph/,'차트·데이터'],[/computer|phone|monitor|printer|battery|plug|wifi/,'기기·설비'],
        [/animal|bird|cat|dog|fish|rabbit|turtle/,'동물'],[/food|fruit|cooking|coffee|utensils/,'음식'],
        [/health|medical|sport|heart|fitness/,'건강·스포츠'],[/font|text|file|document|book|letter/,'문자·문서'],
        [/camera|video|music|audio|image/,'미디어'],[/user|person|message|chat|smile/,'소통·사람'],
        [/currency|shopping|payment|credit|wallet/,'쇼핑·금융'],[/code|terminal|git|system/,'개발·시스템'],
        [/shape|square|circle|triangle|polygon|paint|palette/,'디자인·도형']]) {
          if(pattern.test(haystack)){category=value;break;}
        }
      const name=id.replaceAll('-',' '),keywords=[category,...tags].join(' ');
      expanded.push({category,parts:[name,i===0?id:'-',i===1?id:'-',keywords]});
    }
    for(const {category,parts:[name,tabler,lucide,keywords]} of expanded) {
      const id=i===0?tabler:lucide;if(id==='-')continue;
      // Thin, consistent neutral strokes. Keep original source and license too.
      const original=fs.readFileSync(path.join(p.root,p.dir,id+'.svg'),'utf8');
      const svg=original.replaceAll('currentColor','#202020').replace(/stroke-width="2"/g,'stroke-width="1.5"');
      const file=`라인 아이콘/${p.name}/${category}/${name}.png`;
      write(file,await sharp(Buffer.from(svg)).resize(512,512).png().toBuffer());
      write(file+'.asset.xml',`<asset kind="icon" style="${p.style}" category="${category}" name="${name}" keywords="${xml(keywords+' '+id+' '+p.name)}"/>`);
      write(`.sources/${p.style}/${id}.svg`,original);
      entries.push({file,kind:'icon',style:p.style,category,name,keywords,source:id});
    }
    write(`.licenses/${p.name}-LICENSE.txt`,fs.readFileSync(path.join(p.root,'LICENSE')));
  }
  write('.line-icons-catalog.json',JSON.stringify(entries,null,2));
  write('.licenses/LINE-ICONS-SOURCES.txt',packs.map(p=>`${p.name}: ${p.pkg} ${p.version}\n${p.url}\n`).join('\n')+'Original SVGs retained under .sources. PNG derivatives use 1.5px neutral strokes on a 24px grid, rendered at 512px. Lucide license includes the Feather-derived MIT notices.\n');
  const files=[];
  function walk(dir){for(const e of fs.readdirSync(dir,{withFileTypes:true})){const file=path.join(dir,e.name);if(e.isDirectory())walk(file);else if(e.name!=='.manifest.json')files.push({path:path.relative(root,file).replaceAll('\\','/'),sha256:crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex')});}}
  walk(root);
  const old=['.catalog-v2.json','.program-catalog.json'].reduce((n,f)=>n+JSON.parse(fs.readFileSync(path.join(root,f))).length,0);
  write('.manifest.json',JSON.stringify({version:4,assets:old+entries.length,files},null,2));
  console.log(JSON.stringify({added:entries.length,packs:packs.map(p=>({name:p.name,version:p.version,count:entries.filter(x=>x.style===p.style).length})),total:old+entries.length}));
}
main().catch(error=>{console.error(error);process.exitCode=1;});
