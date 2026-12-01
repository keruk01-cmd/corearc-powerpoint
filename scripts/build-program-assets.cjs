const fs=require('fs'),path=require('path'),crypto=require('crypto');
const sharp=require('../.dev-assets/node_modules/sharp');
const root=path.resolve(__dirname,'../BYX_PowerPoint_Tools/assets-v2');
const source=path.resolve(__dirname,'../.dev-assets/node_modules/@material-symbols/svg-400');
const programs=[
 ['교통·항공','비행기','flight','항공 공항 airplane aircraft'],['교통·항공','이륙','flight_takeoff','공항 항공'],['교통·항공','착륙','flight_land','공항 항공'],
 ['교통·수상','선박','directions_boat','배 항구 여객선 ship ferry'],['교통·수상','요트','sailing','마리나 수상 yacht'],['교통·수상','수상주택','houseboat','선상 houseboat'],
 ['교통·대중교통','버스','directions_bus','대중교통 bus'],['교통·대중교통','버스 정류장','bus_map_pin','버스스탑 버스정류장 bus stop'],['교통·대중교통','기차','train','철도 역 train railway'],['교통·대중교통','지하철','subway','전철 도시철도'],['교통·대중교통','트램','tram','노면전차'],['교통·대중교통','환승센터','commute','교통 환승'],['교통·도로','택시','local_taxi','택시승강장'],['교통·도로','공항 셔틀','airport_shuttle','셔틀버스'],['교통·도로','물류 차량','local_shipping','트럭 배송'],
 ['건축 프로그램·주거','아파트','apartment','공동주택 주거 apartment'],['건축 프로그램·주거','빌라','villa','저층 주택 villa'],['건축 프로그램·주거','다세대주택','house_siding','다세대 공동주택'],['건축 프로그램·주거','단독주택','cottage','단독 전원주택'],['건축 프로그램·주거','연립주택','holiday_village','연립 타운하우스'],['건축 프로그램·주거','주상복합','home_work','주거 상업 복합'],['건축 프로그램·주거','기숙사','gite','학생 숙소 숙박'],
 ['건축 프로그램·교육','어린이집','child_care','보육 어린이 유아 daycare'],['건축 프로그램·교육','유치원','toys_and_games','유아 교육 kindergarten'],['건축 프로그램·교육','학교',null,'초등학교 초등 교육 school'],['건축 프로그램·교육','중학교',null,'중등 교육 middle school'],['건축 프로그램·교육','고등학교',null,'고등 교육 high school'],['건축 프로그램·교육','대학교','school','대학 캠퍼스 university'],['건축 프로그램·교육','도서관','local_library','도서 열람 독서'],
 ['건축 프로그램·휴양','사우나','sauna','싸우나 sauna'],['건축 프로그램·휴양','찜질방','hot_tub','찜질 스파 spa'],['건축 프로그램·휴양','목욕탕','bathtub','공중목욕 bath'],['건축 프로그램·휴양','샤워실','shower','샤워 shower'],['건축 프로그램·휴양','수영장','pool','수영 스포츠'],
 ['건축 프로그램·업무','회사','corporate_fare','기업 오피스 업무 office'],['건축 프로그램·업무','사무실','business_center','사무 업무'],['건축 프로그램·업무','회의실','meeting_room','회의 미팅'],
 ['건축 프로그램·상업','판매시설','store','상업 판매 유통'],['건축 프로그램·상업','소매점','storefront','소매 매장 retail'],['건축 프로그램·상업','편의점','local_convenience_store','생활 편의'],['건축 프로그램·상업','음식점','restaurant','식당 레스토랑 restaurant'],['건축 프로그램·상업','카페','local_cafe','커피 cafe'],['건축 프로그램·상업','소품점','shopping_bag','소품 잡화 생활용품'],['건축 프로그램·상업','패션 매장','checkroom','패션 의류 옷 fashion'],['건축 프로그램·상업','쇼핑몰','local_mall','백화점 복합쇼핑'],
 ['건축 프로그램·문화','전시장','gallery_thumbnail','전시 갤러리 exhibition'],['건축 프로그램·문화','미술관','palette','미술 아트 art gallery'],['건축 프로그램·문화','박물관','museum','전시 역사 museum'],
 ['건축 프로그램·공공','청사','account_balance','관공서 행정 시청 구청'],['건축 프로그램·공공','경찰서','local_police','경찰 치안'],['건축 프로그램·공공','소방서','local_fire_department','소방 안전'],['건축 프로그램·공공','우체국','local_post_office','우편'],['건축 프로그램·의료','병원','local_hospital','종합병원 의료'],['건축 프로그램·의료','약국','local_pharmacy','약 의약']
];
const xml=s=>s.replaceAll('&','&amp;').replaceAll('"','&quot;');
const write=(file,data)=>{fs.mkdirSync(path.dirname(file),{recursive:true});fs.writeFileSync(file,data)};
function school(name,style){const level=name==='학교'?1:name==='중학교'?2:3;let body=`<path d="M3 21V10h18v11H3M2 10l10-7 10 7M10 21v-5h4v5M12 3V1h5v3h-5"/>`;for(let y=0;y<level;y++)for(const x of [5,17])body+=`<path d="M${x} ${12+y*2.6}h2"/>`;if(level===2)body+='<path d="M9 8h6"/>';if(level===3)body+='<circle cx="12" cy="7" r="1"/>';return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><g fill="none" stroke="#202020" stroke-width="1.5" stroke-linecap="${style==='rounded'?'round':'square'}" stroke-linejoin="${style==='rounded'?'round':'miter'}">${body}</g></svg>`;}
async function main(){const entries=[];for(const [category,name,id,keywords] of programs)for(const style of ['rounded','outlined']){
 let svg=id?fs.readFileSync(path.join(source,style,id+'.svg'),'utf8').replace('<path ','<path fill="#202020" '):school(name,style);
 const relative=`프로그램 확장/${category}/${style}/${name}.png`;
 write(path.join(root,relative),await sharp(Buffer.from(svg)).resize(384,384).png().toBuffer());
 write(path.join(root,relative+'.asset.xml'),`<asset kind="icon" style="${style}" category="${category}" name="${name}" keywords="${xml(keywords)}"/>`);
 write(path.join(root,'.sources','programs',style,name+'.svg'),svg);entries.push({file:relative,kind:'icon',category,name,style,keywords});
 }
 write(path.join(root,'.program-catalog.json'),JSON.stringify(entries,null,2));
 write(path.join(root,'.licenses','PROGRAMS.txt'),'Program expansion: Material Symbols derivatives, Apache 2.0; see Google-Material-Symbols-LICENSE.txt. Three school-building glyphs are original COREARC SVG artwork. Category labels are functional diagram symbols, not statutory building-use classifications.\n');
 const files=[];function walk(dir){for(const e of fs.readdirSync(dir,{withFileTypes:true})){const f=path.join(dir,e.name);if(e.isDirectory())walk(f);else if(e.name!=='.manifest.json')files.push({path:path.relative(root,f).replaceAll('\\','/'),sha256:crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex')});}}walk(root);
 const base=JSON.parse(fs.readFileSync(path.join(root,'.catalog-v2.json'))).length;
 write(path.join(root,'.manifest.json'),JSON.stringify({version:3,assets:base+entries.length,files},null,2));console.log(JSON.stringify({programs:programs.length,variants:entries.length,total:base+entries.length}));
}
main().catch(e=>{console.error(e);process.exitCode=1});
