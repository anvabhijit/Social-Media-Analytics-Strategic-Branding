import fs from "node:fs/promises";
import path from "node:path";
import {fileURLToPath} from "node:url";
import {Workbook,SpreadsheetFile} from "@oai/artifact-tool";
const root=process.argv[2]||path.resolve(path.dirname(fileURLToPath(import.meta.url)),"..");
const output=process.argv[3]||path.join(root,"workbook");
const d=JSON.parse(await fs.readFile(path.join(root,"data/workbook_inputs.json"),"utf8"));
const summary=JSON.parse(await fs.readFile(path.join(root,"data/summary.json"),"utf8"));
const wb=Workbook.create({defaultFont:"Helvetica Neue"});
wb.calculationSettings={...wb.calculationSettings,mode:"autoNoTable",iterate:true,iterateCount:100,iterateDelta:0.001};
const names=["Dashboard","Content","Campaigns","Hashtags","Trends","Weekly","Posts"];
const sheets=Object.fromEntries(names.map(n=>[n,wb.worksheets.add(n)]));
const F="Helvetica Neue",dark="#233B50",blue="#336B87",pale="#E7EFF4";
const sh=n=>sheets[n], r=(n,a)=>sh(n).getRange(a);
const value=(n,a,v)=>{r(n,a).values=[[v]]};
const formula=(n,a,f)=>{r(n,a).formulas=[[f]]};
const values=(n,row,col,m)=>{sh(n).getRangeByIndexes(row-1,col-1,m.length,m[0].length).values=m};
const formulas=(n,row,col,m)=>{sh(n).getRangeByIndexes(row-1,col-1,m.length,m[0].length).formulas=m};
const excelDate=s=>Math.round((Date.parse(s+"T00:00:00Z")-Date.UTC(1899,11,30))/86400000);
const col=(i)=>String.fromCharCode(65+i);
function init(n,title,last,end){
 const s=sh(n);s.showGridLines=false;s.tabColor=(n==="Dashboard"?dark:n==="Posts"||n==="Weekly"?"#A6BAC5":blue);
 r(n,`A1:${last}${end}`).format.font={name:F,size:10,color:"#182C3B"};
 r(n,`A1:${last}${end}`).format.verticalAlignment="center";
 r(n,`A1:${last}${end}`).format.rowHeight=14;
 r(n,`A1:A${end}`).format.columnWidth=2.83203125;
 r(n,"B2").values=[[title]];r(n,"B2").format.font={name:F,size:14,bold:true,color:dark};
 r(n,`B2:${last}2`).format.borders={bottom:{style:"thin",color:"#A9C5D2"}};
 r(n,"B2").format.rowHeight=22;
 value(n,"B3",n);r(n,"B3").format.font={name:F,size:10,color:"#587183",italic:true};
 s.printLayout={...s.printLayout,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0};
}
function widths(n,cols){for(let [c,w] of Object.entries(cols))r(n,`${c}:${c}`).format.columnWidth=w}
function header(n,row,labels,start=2){values(n,row,start,[labels]);const a=sh(n).getRangeByIndexes(row-1,start-1,1,labels.length);a.format.fill=dark;a.format.font={name:F,size:10,color:"#FFFFFF",bold:true};a.format.horizontalAlignment="center";a.format.rowHeight=14;}
function section(n,row,label,last){value(n,`A${row}`,"x");r(n,`A${row}`).format.font.color="#A3B4BE";value(n,`B${row}`,label);r(n,`B${row}:${last}${row}`).format.fill=pale;r(n,`B${row}:${last}${row}`).format.font.bold=true;r(n,`B${row}:${last}${row}`).format.rowHeight=18;}
function fmt(n,a,code){r(n,a).setNumberFormat(code);r(n,a).format.horizontalAlignment="right"}
function note(n,a,text){value(n,a,text);r(n,a).format.font={name:F,size:10,color:"#587183",italic:true}}
function chart(n,type,position,range,title,axisFormat,seriesColor=blue){
 const s=sh(n);const c=s.charts.add(type,r(n,range));c.title=title;c.titleTextStyle.fontSize=12;c.titleTextStyle.typeface=F;c.hasLegend=false;c.setPosition(position[0],position[1]);
 c.xAxis={axisType:"textAxis",textStyle:{typeface:F,fontSize:10},majorGridlines:null,minorGridlines:null};
 c.yAxis={numberFormatCode:axisFormat,numberFormatSourceLinked:false,textStyle:{typeface:F,fontSize:10},majorGridlines:{fill:"#E2E8EC",width:1}};
 if(c.series.items.length){if(type==="line")c.series.items[0].line={fill:seriesColor,style:"solid",width:2};else c.series.items[0].fill=seriesColor}
 return c;
}
const endP=5+d.posts.length,endW=5+d.weekly.length,endB=19+d.bridge.length;
const PR=c=>`'Posts'!$${c}$6:$${c}$${endP}`;
const WR=c=>`'Weekly'!$${c}$6:$${c}$${endW}`;
const platforms=["Facebook","Instagram","Twitter","YouTube"],types=["Image","Carousel","Reel","Story","Video","Text"];
// Source post facts and live metrics.
init("Posts","Clean post facts and metrics","Q",endP);widths("Posts",{B:12,C:16,D:15,E:16,F:11,G:11,H:12,I:13,J:12,K:11,L:14,M:40,N:15,O:15,P:13,Q:12});
note("Posts","D3","Synthetic post records. Duplicate and invalid raw rows were excluded by the generator.");
header("Posts",5,["Post ID","Platform","Date","Content type","Likes","Shares","Comments","Impressions","Reach","Clicks","Campaign ID","Hashtags","Engagements","Engagement rate","CTR","Rate rank"]);
values("Posts",6,2,d.posts.map(p=>[p.Post_ID,p.Platform,excelDate(p.Date),p.Content_Type,p.Likes,p.Shares,p.Comments,p.Impressions,p.Reach,p.Clicks,p.Campaign_ID,p.Hashtags]));
formulas("Posts",6,14,d.posts.map((p,i)=>{const k=i+6;return [`=SUM(F${k}:H${k})`,`=IFERROR(N${k}/I${k},"n.a.")`,`=IFERROR(K${k}/I${k},"n.a.")`,`=IF(I${k}=0,"",RANK(O${k},$O$6:$O$${endP},0)+COUNTIF($O$6:O${k},O${k})-1)`]}));
fmt("Posts",`D6:D${endP}`,"yyyy-mm-dd");fmt("Posts",`F6:K${endP}`,"#,##0");fmt("Posts",`N6:N${endP}`,"#,##0");fmt("Posts",`O6:P${endP}`,"0.00%");fmt("Posts",`Q6:Q${endP}`,"0");
sh("Posts").freezePanes.freezeRows(5);
// Content summary
init("Content","Content and platform performance","L",66);widths("Content",{B:18,C:16,D:15,E:16,F:16,G:16,H:13,I:14,J:14,K:15,L:15});
section("Content",5,"Platform performance","H");header("Content",6,["Platform","Posts","Impressions","Engagements","Engagement rate","Clicks","CTR"]);
for(let i=0;i<4;i++){
 let k=7+i;value("Content",`B${k}`,platforms[i]);formulas("Content",k,3,[[`=COUNTIF(${PR("C")},B${k})`,`=SUMIFS(${PR("I")},${PR("C")},B${k})`,`=SUMIFS(${PR("N")},${PR("C")},B${k})`,`=IFERROR(E${k}/D${k},"n.a.")`,`=SUMIFS(${PR("K")},${PR("C")},B${k})`,`=IFERROR(G${k}/D${k},"n.a.")`]]);
}
value("Content","B11","All platforms");formulas("Content",11,3,[["=SUM(C7:C10)","=SUM(D7:D10)","=SUM(E7:E10)",'=IFERROR(E11/D11,"n.a.")',"=SUM(G7:G10)",'=IFERROR(G11/D11,"n.a.")']]);r("Content","B11:H11").format.font.bold=true;
section("Content",14,"Content-type performance","H");header("Content",15,["Content type","Posts","Impressions","Engagements","Engagement rate","Clicks","CTR"]);
types.forEach((t,i)=>{let k=i+16;value("Content",`B${k}`,t);formulas("Content",k,3,[[`=COUNTIF(${PR("E")},B${k})`,`=SUMIFS(${PR("I")},${PR("E")},B${k})`,`=SUMIFS(${PR("N")},${PR("E")},B${k})`,`=IFERROR(E${k}/D${k},"n.a.")`,`=SUMIFS(${PR("K")},${PR("E")},B${k})`,`=IFERROR(G${k}/D${k},"n.a.")`]])});
section("Content",24,"Platform and content breakdown","L");header("Content",25,["Platform","Content type","Posts","Likes","Shares","Comments","Impressions","Engagements","Engagement rate","Clicks","CTR"]);
let k=26;for(const p of platforms)for(const t of types){values("Content",k,2,[[p,t]]);const sum=c=>`=SUMIFS(${PR(c)},${PR("C")},B${k},${PR("E")},C${k})`;formulas("Content",k,4,[[`=COUNTIFS(${PR("C")},B${k},${PR("E")},C${k})`,sum("F"),sum("G"),sum("H"),sum("I"),sum("N"),`=IFERROR(I${k}/H${k},"n.a.")`,sum("K"),`=IFERROR(K${k}/H${k},"n.a.")`]]);k++;}
section("Content",52,"Top ten posts by engagement rate","H");header("Content",53,["Rank","Post ID","Platform","Content type","Engagements","Impressions","Engagement rate"]);
for(let i=0;i<10;i++){let row=54+i;value("Content",`B${row}`,i+1);formulas("Content",row,3,[["B","C","E","N","I","O"].map(c=>`=INDEX(${PR(c)},MATCH(B${row},${PR("Q")},0))`)])}
for(const a of ["C7:E11","G7:G11","C16:E21","G16:G21","D26:I49","K26:K49","F54:G63"])fmt("Content",a,"#,##0");
for(const a of ["F7:F11","H7:H11","F16:F21","H16:H21","J26:J49","L26:L49","H54:H63"])fmt("Content",a,"0.00%");
note("Content","B65","Weighted rate = total likes, shares and comments divided by total impressions. Zero-impression post ranks are excluded.");
// Campaign budget efficiency
init("Campaigns","Campaign performance and budget efficiency","O",13);widths("Campaigns",{B:13,C:23,D:14,E:14,F:18,G:14,H:10,I:15,J:15,K:14,L:13,M:16,N:16,O:17});
note("Campaigns","D3","Synthetic budget is a planned comparison base, not actual attributed spend or financial ROI.");
header("Campaigns",5,["Campaign ID","Campaign","Start date","End date","Objective","Budget","Posts","Impressions","Engagements","Eng. rate","Clicks","Eng. / budget","Clicks / budget","Impr. / budget"]);
values("Campaigns",6,2,d.campaigns.map(c=>[c.Campaign_ID,c.Campaign_Name,excelDate(c.Start_Date),excelDate(c.End_Date),c.Objective,c.Budget]));
for(let k=6;k<=9;k++){const sum=c=>`=SUMIFS(${PR(c)},${PR("L")},B${k})`;formulas("Campaigns",k,8,[[`=COUNTIF(${PR("L")},B${k})`,sum("I"),sum("N"),`=IFERROR(J${k}/I${k},"n.a.")`,sum("K"),`=IFERROR(J${k}/G${k},"n.a.")`,`=IFERROR(L${k}/G${k},"n.a.")`,`=IFERROR(I${k}/G${k},"n.a.")`]])}
fmt("Campaigns","D6:E9","yyyy-mm-dd");fmt("Campaigns","G6:J9","#,##0");fmt("Campaigns","K6:K9","0.00%");fmt("Campaigns","L6:L9","#,##0");fmt("Campaigns","M6:O9","0.00");
// Hashtags, normalized bridge
init("Hashtags","Hashtag performance","F",endB);widths("Hashtags",{B:23,C:18,D:16,E:17,F:18});
note("Hashtags","D3","A post counts once per distinct normalized tag; totals across tags overlap.");
header("Hashtags",5,["Hashtag","Post count","Engagements","Eng. / post","Eng. rate"]);
const tags=[...new Set(d.bridge.map(x=>x.Hashtag))].sort();tags.forEach((tag,i)=>{let k=i+6;value("Hashtags",`B${k}`,tag);formulas("Hashtags",k,3,[[`=COUNTIF($C$20:$C$${endB},B${k})`,`=SUMIFS($D$20:$D$${endB},$C$20:$C$${endB},B${k})`,`=IFERROR(D${k}/C${k},"n.a.")`,`=IFERROR(D${k}/SUMIFS($E$20:$E$${endB},$C$20:$C$${endB},B${k}),"n.a.")`]])});
fmt("Hashtags","C6:D13","#,##0");fmt("Hashtags","E6:E13","0.00");fmt("Hashtags","F6:F13","0.00%");
section("Hashtags",18,"Distinct post and hashtag bridge","E");header("Hashtags",19,["Post ID","Hashtag","Engagements","Impressions"]);
const index=new Map(d.posts.map((p,i)=>[p.Post_ID,i+6]));
values("Hashtags",20,2,d.bridge.map(b=>[b.Post_ID,b.Hashtag]));
formulas("Hashtags",20,4,d.bridge.map(b=>{let k=index.get(b.Post_ID);return [`='Posts'!N${k}`,`='Posts'!I${k}`]}));fmt("Hashtags",`D20:E${endB}`,"#,##0");
// Weekly records by platform then date
init("Weekly","Weekly follower records and growth","L",endW);widths("Weekly",{B:16,C:16,D:18,E:16,F:14,G:18,H:15,I:15,J:15,K:16,L:16});
note("Weekly","D3","Monday week starts; balances are per-platform stocks. 3-week moving average excluded until three weeks available.");
header("Weekly",5,["Week start","Platform","Opening followers","New followers","Unfollows","Closing followers","Ad spend","Net followers","Net growth rate","Balance check","3-week avg new"]);
const weekly=[...d.weekly].sort((a,b)=>a.Platform.localeCompare(b.Platform)||a.Week_Start.localeCompare(b.Week_Start));
values("Weekly",6,2,weekly.map(w=>[excelDate(w.Week_Start),w.Platform,w.Opening_Followers,w.New_Followers,w.Unfollows,w.Closing_Followers,w.Ad_Spend]));
formulas("Weekly",6,9,weekly.map((w,i)=>{const k=i+6;return [`=E${k}-F${k}`,`=IFERROR(I${k}/D${k},"n.a.")`,`=G${k}-D${k}-I${k}`,i%50<2?'=""':`=AVERAGE(E${k-2}:E${k})`]}));
fmt("Weekly",`B6:B${endW}`,"yyyy-mm-dd");fmt("Weekly",`D6:I${endW}`,"#,##0");fmt("Weekly",`J6:J${endW}`,"0.00%");fmt("Weekly",`K6:K${endW}`,"0");fmt("Weekly",`L6:L${endW}`,"#,##0.0");sh("Weekly").freezePanes.freezeRows(5);
// Weekly trend and stock rollup
init("Trends","Follower growth and weekly trends","P",76);widths("Trends",{B:28,C:16,D:16,E:16,F:16,G:17,H:18,I:12,J:12,K:12,L:12,M:12,N:12,O:12,P:12});
section("Trends",5,"Platform follower roll-forward","H");header("Trends",6,["Platform","Opening followers","New followers","Unfollows","Net followers","Closing followers","Net growth rate"]);
let weeks=[...new Set(weekly.map(w=>w.Week_Start))].sort();for(let i=0;i<4;i++){let k=7+i;value("Trends",`B${k}`,platforms[i]);const sum=c=>`=SUMIFS(${WR(c)},${WR("C")},B${k})`;formulas("Trends",k,3,[[`=SUMIFS(${WR("D")},${WR("C")},B${k},${WR("B")},B16)`,sum("E"),sum("F"),`=D${k}-E${k}`,`=SUMIFS(${WR("G")},${WR("C")},B${k},${WR("B")},B65)`,`=IFERROR(F${k}/C${k},"n.a.")`]])}
value("Trends","B11","All platforms");formulas("Trends",11,3,[["=SUM(C7:C10)","=SUM(D7:D10)","=SUM(E7:E10)","=SUM(F7:F10)","=SUM(G7:G10)",'=IFERROR(F11/C11,"n.a.")']]);r("Trends","B11:H11").format.font.bold=true;
section("Trends",14,"Weekly totals across platforms","G");header("Trends",15,["Week start","New followers","Unfollows","Net followers","Ad spend","3-week avg new"]);
for(let i=0;i<50;i++){let k=i+16;value("Trends",`B${k}`,excelDate(weeks[i]));const sum=c=>`=SUMIFS(${WR(c)},${WR("B")},B${k})`;formulas("Trends",k,3,[[sum("E"),sum("F"),`=C${k}-D${k}`,sum("H"),i<2?'=""':`=AVERAGE(C${k-2}:C${k})`]])}
fmt("Trends","C7:G11","#,##0");fmt("Trends","H7:H11","0.00%");fmt("Trends","B16:B65","yyyy-mm-dd");fmt("Trends","C16:F65","#,##0");fmt("Trends","G16:G65","#,##0.0");
section("Trends",68,"Peak week and spend relationship","G");values("Trends",69,2,[["Peak week new followers"],["Peak new follower count"],["Spend/new followers R²"]]);formulas("Trends",69,3,[["=INDEX(B16:B65,MATCH(MAX(C16:C65),C16:C65,0))"],["=MAX(C16:C65)"],['=IFERROR(CORREL(C16:C65,F16:F65)^2,"n.a.")']]);fmt("Trends","C69","yyyy-mm-dd");fmt("Trends","C70","#,##0");fmt("Trends","C71","0.0000");note("Trends","B73","R² describes the linear association, not ad attribution or causation.");
// Dashboard linked to calculations
init("Dashboard","Social media analytics: synthetic brand snapshot","P",36);widths("Dashboard",{B:26,C:18,D:13,E:13,F:13,G:13,H:13,I:13,J:13,K:13,L:13,M:13,N:13,O:13,P:13});
note("Dashboard","D3","Synthetic demonstration only. 2024-06-03 to 2025-05-18. No actual brand records.");
section("Dashboard",5,"Performance indicators","C");header("Dashboard",6,["Metric","Value"]);
const metrics=[["Posts","='Content'!C11","#,##0"],["Impressions","='Content'!D11","#,##0"],["Engagements","='Content'!E11","#,##0"],["Weighted engagement rate","='Content'!F11","0.00%"],["Clicks","='Content'!G11","#,##0"],["Click-through rate","='Content'!H11","0.00%"],["New followers","='Trends'!D11","#,##0"],["Unfollows","='Trends'!E11","#,##0"],["Net followers","='Trends'!F11","#,##0"],["Net follower growth","='Trends'!H11","0.00%"]];
metrics.forEach(([lbl,f,format],i)=>{const k=i+7;value("Dashboard",`B${k}`,lbl);formula("Dashboard",`C${k}`,f);fmt("Dashboard",`C${k}`,format)});r("Dashboard","B10:C10").format.font.bold=true;r("Dashboard","B15:C15").format.font.bold=true;
section("Dashboard",19,"Platform rates","D");header("Dashboard",20,["Platform","Engagement rate","CTR"]);
for(let i=0;i<4;i++){let k=21+i;formulas("Dashboard",k,2,[[`='Content'!B${7+i}`,`='Content'!F${7+i}`,`='Content'!H${7+i}`]])}
fmt("Dashboard","C21:D24","0.00%");
section("Dashboard",26,"Campaign efficiency","C");header("Dashboard",27,["Campaign","Eng. / budget"]);
for(let i=0;i<4;i++){let k=28+i;formulas("Dashboard",k,2,[[`='Campaigns'!C${6+i}`,`='Campaigns'!M${6+i}`]])}
fmt("Dashboard","C28:C31","0.00");
note("Dashboard","B34","Engagement per budget is an efficiency proxy, not profit-based ROI.");
note("Dashboard","B35","See Content, Campaigns, Hashtags and Trends for detailed analyses.");
// Perform charts after formulas and keep chart sources live.
const c=chart("Dashboard","bar",["F5","P17"],"B20:D24","Platform engagement rate and CTR","0.0%");c.hasLegend=true;c.legend={position:"top",textStyle:{typeface:F}};if(c.series.items[1])c.series.items[1].fill=dark;
const c2=chart("Dashboard","bar",["F19","P33"],"B27:C31","Campaign engagements per budget unit","0.0",blue);
// Trend chart using weekly date formula-linked data and unambiguous date format.
const line=sh("Trends").charts.add("line",[r("Trends","B15:B65"),r("Trends","C15:C65"),r("Trends","G15:G65")]);line.title="New followers and 3-week average";line.titleTextStyle.typeface=F;line.titleTextStyle.fontSize=12;line.setPosition("I15","P34");line.hasLegend=true;line.legend={position:"top",textStyle:{typeface:F}};line.xAxis={axisType:"dateAxis",numberFormatCode:"mmm yy",numberFormatSourceLinked:false,tickLabelInterval:8,textStyle:{typeface:F,fontSize:10},majorGridlines:null};line.yAxis={numberFormatCode:"#,##0",numberFormatSourceLinked:false,majorGridlines:{fill:"#E2E8EC",width:1}};if(line.series.items[0])line.series.items[0].line={fill:blue,style:"solid",width:2};if(line.series.items[1])line.series.items[1].line={fill:dark,style:"dashed",width:2};
await fs.mkdir(output,{recursive:true});
console.log("Recalculating workbook...");
wb.recalculate();
const check=await wb.inspect({kind:"table",range:"Dashboard!B6:C16",include:"values,formulas",tableMaxRows:11,tableMaxCols:2});console.log(check.ndjson);
const errors=await wb.inspect({kind:"match",searchTerm:"#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#SPILL!|#CALC!",options:{useRegex:true,maxResults:30},summary:"final formula error scan"});console.log(errors.ndjson);
const baseline=r("Dashboard","C9").values[0][0], followerBaseline=r("Dashboard","C15").values[0][0];
const inputCell=r("Posts","F6"),original=inputCell.values[0][0];inputCell.values=[[original+10]];wb.recalculate();
if(r("Dashboard","C9").values[0][0]!==baseline+10||r("Dashboard","C15").values[0][0]!==followerBaseline)throw Error("Live formula change check failed");
inputCell.values=[[original]];wb.recalculate();if(r("Dashboard","C9").values[0][0]!==baseline)throw Error("Restoration check failed");
const impressions=r("Posts","I6"),originalImpressions=impressions.values[0][0];impressions.values=[[0]];wb.recalculate();
if(r("Posts","O6").values[0][0]!=="n.a.")throw Error("Undefined rate check failed");
impressions.values=[[originalImpressions]];wb.recalculate();
if(r("Dashboard","C8").values[0][0]!==summary.overall.impressions)throw Error("Impressions restore failed");
console.log("Live input change, zero-denominator, and restore passed.");
console.log("Exporting workbook...");
const xlsx=await SpreadsheetFile.exportXlsx(wb);await xlsx.save(path.join(output,"Social-Media-Analytics.xlsx"));
try{
 const ranges={Dashboard:"A1:P36",Content:"A1:H24",Campaigns:"A1:O13",Hashtags:"A1:F26",Trends:"A1:P34",Weekly:"A1:L15",Posts:"A1:Q15"};
 for(const [name,range] of Object.entries(ranges)){const preview=await wb.render({sheetName:name,range,scale:1,format:"png"});await fs.writeFile(path.join(output,`preview-${name}.png`),new Uint8Array(await preview.arrayBuffer()));}
}catch(e){console.log("Render limitation:",String(e))}
