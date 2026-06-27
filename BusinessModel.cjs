"use strict";
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType,
  PageBreak, Header, Footer
} = require("docx");
const fs = require("fs");

const GREEN="1B5E20",MID="2E7D32",LIGHT="E8F5E9",MLIGHT="C8E6C9";
const PURPLE="4A148C",PURPLT="EDE7F6";
const GOLD="7B5800",GOLDBG="FFF8E1";
const DARK="1A1A1A",GREY="F5F5F5",MGREY="CCCCCC",WHITE="FFFFFF";
const FULL=9360;
const bd=(c)=>({style:BorderStyle.SINGLE,size:1,color:c||MGREY});
const bds=(c)=>({top:bd(c),bottom:bd(c),left:bd(c),right:bd(c)});

function h1(text,color=GREEN){
  return new Paragraph({spacing:{before:360,after:140},
    shading:{fill:color,type:ShadingType.CLEAR},
    children:[new TextRun({text:"  "+text,font:"Georgia",size:28,bold:true,color:WHITE})]});
}
function h2(text){
  return new Paragraph({spacing:{before:260,after:100},
    border:{left:{style:BorderStyle.THICK,size:18,color:MID,space:8}},
    children:[new TextRun({text,font:"Georgia",size:24,bold:true,color:MID})]});
}
function h3(text,color=GOLD){
  return new Paragraph({spacing:{before:180,after:80},
    children:[new TextRun({text,font:"Calibri",size:22,bold:true,color})]});
}
function p(text,opts={}){
  return new Paragraph({spacing:{before:60,after:100},
    children:[new TextRun({text,font:"Calibri",size:22,
      bold:opts.bold||false,italics:opts.italic||false,color:opts.color||DARK})]});
}
function lv(label,val,labelColor=MID){
  return new Paragraph({spacing:{before:50,after:70},children:[
    new TextRun({text:label+": ",font:"Calibri",size:22,bold:true,color:labelColor}),
    new TextRun({text:val,font:"Calibri",size:22,color:DARK})]});
}
function bull(text,lvl=0){
  return new Paragraph({numbering:{reference:"bul",level:lvl},spacing:{before:40,after:55},
    children:[new TextRun({text,font:"Calibri",size:22,color:DARK})]});
}
function sp(n=1){return Array.from({length:n},()=>new Paragraph({spacing:{before:0,after:0},children:[new TextRun("")]}));}
function pb(){return new Paragraph({children:[new PageBreak()]});}

function box(children,fill=LIGHT,borderColor=MID){
  return new Table({width:{size:FULL,type:WidthType.DXA},columnWidths:[FULL],
    rows:[new TableRow({children:[new TableCell({
      shading:{fill,type:ShadingType.CLEAR},
      borders:{top:bd(borderColor),bottom:bd(borderColor),left:{style:BorderStyle.SINGLE,size:8,color:borderColor},right:bd(borderColor)},
      margins:{top:160,bottom:160,left:220,right:220},children
    })]})]});
}

function tbl(headers,rows,colW,hdrFill=GREEN){
  const hRow=new TableRow({children:headers.map((h,i)=>new TableCell({
    width:{size:colW[i],type:WidthType.DXA},
    shading:{fill:hdrFill,type:ShadingType.CLEAR},borders:bds(MGREY),
    margins:{top:80,bottom:80,left:110,right:110},
    children:[new Paragraph({children:[new TextRun({text:h,font:"Calibri",size:19,bold:true,color:WHITE})]})]
  }))});
  const dRows=rows.map((row,ri)=>new TableRow({children:row.map((cell,ci)=>new TableCell({
    width:{size:colW[ci],type:WidthType.DXA},
    shading:{fill:ri%2===0?WHITE:GREY,type:ShadingType.CLEAR},borders:bds(MGREY),
    margins:{top:75,bottom:75,left:110,right:110},
    children:[new Paragraph({children:[new TextRun({text:cell,font:"Calibri",size:19,color:DARK})]})]
  }))}));
  return new Table({width:{size:colW.reduce((a,b)=>a+b,0),type:WidthType.DXA},columnWidths:colW,rows:[hRow,...dRows]});
}

// 3-panel row for Triple Bottom Line
function triPanel(items) {
  // items: [{title, fill, border, bullets}]
  return new Table({width:{size:FULL,type:WidthType.DXA},columnWidths:[3000,3000,3000],
    rows:[new TableRow({children:items.map(item=>new TableCell({
      width:{size:3000,type:WidthType.DXA},
      shading:{fill:item.fill,type:ShadingType.CLEAR},
      borders:{top:bd(item.border),bottom:bd(item.border),
               left:bd(item.border),right:bd(item.border)},
      margins:{top:150,bottom:150,left:160,right:160},
      children:[
        new Paragraph({spacing:{before:0,after:80},
          children:[new TextRun({text:item.title,font:"Georgia",size:22,bold:true,color:item.titleColor||DARK})]}),
        ...item.bullets.map(b=>new Paragraph({
          numbering:{reference:"bul",level:0},spacing:{before:30,after:40},
          children:[new TextRun({text:b,font:"Calibri",size:19,color:DARK})]}))
      ]
    }))})]});
}

const doc=new Document({
  numbering:{config:[{reference:"bul",levels:[
    {level:0,format:"bullet",text:"\u2022",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:560,hanging:280}}}},
    {level:1,format:"bullet",text:"\u25E6",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:1000,hanging:280}}}}
  ]}]},
  sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:1080,right:1080,bottom:1080,left:1080}}},
    headers:{default:new Header({children:[new Paragraph({
      border:{bottom:{style:BorderStyle.SINGLE,size:4,color:MID,space:4}},
      spacing:{before:0,after:120},
      children:[new TextRun({text:"REFORMED CREATIONS  |  Business Model Document  |  May 2026",font:"Calibri",size:17,color:MID})]
    })]})},
    footers:{default:new Footer({children:[new Paragraph({
      border:{top:{style:BorderStyle.SINGLE,size:4,color:MID,space:4}},
      spacing:{before:80,after:0},
      children:[new TextRun({text:"Samaa Shariff  |  samaa@reformedcreations.co.ke  |  Kilifi, Kenya",font:"Calibri",size:16,color:"888888"})]
    })]})},
    children:[

// COVER
new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:500,after:100},
  children:[new TextRun({text:"REFORMED CREATIONS",font:"Georgia",size:56,bold:true,color:MID})]}),
new Paragraph({alignment:AlignmentType.CENTER,spacing:{before:0,after:160},
  children:[new TextRun({text:"Transforming Plastic Waste into Sustainable Jewellery",font:"Calibri",size:26,italics:true,color:"555555"})]}),
new Paragraph({alignment:AlignmentType.CENTER,shading:{fill:GREEN,type:ShadingType.CLEAR},
  spacing:{before:100,after:100},
  children:[new TextRun({text:"  BUSINESS MODEL DOCUMENT  |  MAY 2026  ",font:"Georgia",size:28,bold:true,color:WHITE})]}),
...sp(2),
box([lv("Business","Reformed Creations — Eco-Fashion Social Enterprise, Kilifi Kenya"),
     lv("Founders","Samaa Shariff (CEO)  &  Fridah Santa (Operations Lead)"),
     lv("Founded","December 2022  |  Revenue since November 2024"),
     lv("Mission","Transform plastic waste into handcrafted jewellery — creating income for local youth while cleaning Kenya's coast"),
     lv("Slogan",'"From Waste to Wonder — Jewellery with a Story"')]),
...sp(2),
p("This document describes the business model of Reformed Creations in full — how value is created, how revenue is generated, what it costs to operate, who the customers are, and how the business is financed and expected to grow over ten years.",{italic:true,color:"555555"}),

pb(),

// ═══════════════════════════════════════
h1("1. The Green Business Model (Triple Bottom Line)"),
...sp(1),
p("Reformed Creations was built deliberately around all three dimensions of the Triple Bottom Line. This is not a green label applied to a conventional business — the sustainability model is the business model."),
...sp(1),
triPanel([
  {title:"🌍  PLANET",fill:"E8F5E9",border:MID,titleColor:MID,bullets:[
    "Raw material is 100% post-consumer plastic waste collected from Kilifi's coast",
    "Each piece diverts real plastic from beaches, waterways and landfill",
    "Zero toxic chemicals or heavy industry in production",
    "Target: 500 kg+ plastic diverted annually by 2027",
  ]},
  {title:"👥  PEOPLE",fill:PURPLT,border:PURPLE,titleColor:PURPLE,bullets:[
    "All 5 team members are local Kilifi youth under 30",
    "Plastic collectors earn regular part-time income",
    "Business trains community members in artisanal skills",
    "Plans for 3–4 additional hires by 2027",
  ]},
  {title:"💰  PROFIT",fill:GOLDBG,border:GOLD,titleColor:GOLD,bullets:[
    "~50% gross margin from first month of trading",
    "Revenue grew >50% in first 18 months",
    "Profitable from Year 1 without any external funding",
    "KES 156K net income projected Year 1 (2026)",
  ]},
]),
...sp(1),

// ═══════════════════════════════════════
pb(),
h1("2. What We Sell"),
...sp(1),
p("Reformed Creations produces three core product lines. All products are handcrafted entirely from sorted and cleaned recycled plastic waste. The only purchased inputs are small quantities of metal findings, clasps and thread."),
...sp(1),
tbl(
  ["Product","Description","Retail Price","Wholesale Price","Monthly Volume (2026)","Est. Annual Revenue"],
  [
    ["Jewellery","Earrings, necklaces, bracelets and rings. Primary revenue driver. Available in standard and custom designs.","KES 200","KES 150","200 pieces","KES 480,000+"],
    ["Key Holders","Decorative key holders in a variety of designs and colours. Popular as gifts and boutique impulse buys.","KES 150","KES 110","65 pieces","KES 117,000+"],
    ["Charms","Small decorative charms for bracelets, bags and accessories. Entry-level price; often purchased in multiples.","KES 120","KES 90","45 pieces","KES 64,800+"],
    ["Custom Orders","Bespoke designs produced to individual or boutique specifications. 10–15% price premium.","KES 220–250","KES 175","~10 pieces","KES 26,400+"],
    ["TOTAL","—","—","—","310–325 pieces","KES 688,000+"],
  ],
  [1900,3400,1400,1400,1700,1560]
),
...sp(1),
p("Note: prices are reviewed annually and increased in line with Kenya's inflation rate (modelled at 6.5% per year). Boutique wholesale prices are set approximately 25–30% below retail to allow partners a healthy sell-through margin.",{italic:true}),
...sp(1),

// ═══════════════════════════════════════
h1("3. How We Generate Revenue — Sales Channels"),
...sp(1),
h2("3.1  Direct-to-Consumer (B2C)"),
p("Individual customers discover and order directly from Reformed Creations without an intermediary. This channel generates higher revenue per unit (full retail price) and builds direct brand loyalty."),
...sp(1),
tbl(
  ["Step","What Happens","Platform"],
  [
    ["Discovery","Customer sees product content on Instagram or Facebook, or is referred by a friend.","Instagram / Facebook"],
    ["Contact","Customer sends a direct message to enquire about products and prices.","Instagram DM / WhatsApp"],
    ["Order","Customer confirms product choice and delivery preference in writing via WhatsApp.","WhatsApp Business"],
    ["Payment","Customer pays via M-PESA (pre-delivery) or cash on collection for Kilifi orders.","M-PESA / Cash"],
    ["Fulfilment","Order packaged in branded eco-packaging and dispatched or collected within 24–48 hours.","In-person / Courier"],
    ["Follow-up","Delivery confirmed via WhatsApp. Referral programme offered for future orders.","WhatsApp"],
  ],
  [1400,5200,2760]
),
...sp(1),
h2("3.2  Boutique Retail (B2B2C)"),
p("Reformed Creations supplies boutique retail partners who stock and sell products to their own customers. This channel drives higher unit volumes per transaction and provides predictable recurring revenue from monthly restocks."),
...sp(1),
tbl(
  ["Step","What Happens","Terms"],
  [
    ["Acquisition","Co-founder visits boutique in person with a sample kit and wholesale pricing sheet. Boutique agrees to stock on a trial basis.","No minimum initial order"],
    ["Purchase Order","Boutique places a written order (WhatsApp or paper) specifying product mix and quantities.","Typically 35–90 pieces per order"],
    ["Production","Order produced within 5–7 working days for orders up to 60 pieces.","Production lead time: 5–7 days"],
    ["Delivery","Delivered by Gilbert Ashivaka (full-time delivery) directly to boutique premises.","Free delivery within Kilifi/Mombasa"],
    ["Payment","Boutique pays by bank transfer within 14 days of delivery.","14-day payment terms"],
    ["Restock Cycle","Boutiques reorder every 4–8 weeks. Co-founder follows up proactively before stock runs out.","Monthly or bi-monthly cycle"],
  ],
  [1400,5200,2760]
),
...sp(1),
h3("Current Boutique Partners"),
tbl(
  ["Partner","Location","Since","Typical Monthly Order (KES)"],
  [
    ["Boutique Partner 1","Kilifi","December 2024","KES 8,000 – 14,000"],
    ["Boutique Partner 2","Mombasa","May 2025","KES 7,000 – 12,000"],
    ["Target — 5 new partners","Kilifi, Mombasa, Nairobi","By December 2026","—"],
  ],
  [2800,1800,1800,3060]
),
...sp(1),
h2("3.3  Planned: E-Commerce (launching Q3 2026)"),
p("A professional e-commerce website with M-PESA and card payment integration is in development, targeting launch in Q3 2026. This will open national sales, allowing customers across Kenya to order online with courier delivery. This is the primary growth driver projected for Years 2 and 3."),

pb(),

// ═══════════════════════════════════════
h1("4. Cost Structure"),
...sp(1),
p("Reformed Creations has a deliberately lean cost structure. The single most powerful structural advantage is that the primary raw material — plastic waste — is collected at zero cost. This is what enables the ~50% gross margin from day one."),
...sp(1),
h2("4.1  Direct Costs (Cost of Goods Sold)"),
tbl(
  ["Input","Source","Annual Cost (KES)","Notes"],
  [
    ["Metal findings & clasps","Local suppliers — Kilifi/Mombasa","~15,000","The only purchased material input"],
    ["Thread & cord","Local suppliers","~5,000","Used in jewellery assembly"],
    ["Eco-friendly packaging","Supplier","~5,000","Branded packaging per piece"],
    ["Inbound transport (plastic collection)","Fuel/transport for collectors","~6,000","Cost of raw material collection runs"],
    ["TOTAL COGS","—","~31,000","vs KES 879,000 revenue = ~3.5% COGS"],
  ],
  [2600,2200,1800,2760]
),
...sp(1),
p("The primary raw material — post-consumer plastic waste — costs nothing. It is sourced from Kilifi's coastal community as part of the business's social and environmental mission. This is the structural foundation of the business's strong gross margin.",{italic:true}),
...sp(1),
h2("4.2  Operating Costs (Annual, 2026)"),
tbl(
  ["Cost Line","Annual (KES)","Monthly (KES)","Notes"],
  [
    ["Salaries & Wages (total team)","444,000","37,000","2 co-founders + 1 FT delivery + 2 PT collectors"],
    ["Marketing & Social Media","50,000","4,167","Content creation, catalogue printing, campaigns"],
    ["Transport & Delivery","36,000","3,000","Delivery runs; boutique visits"],
    ["Utilities (electricity)","12,000","1,000","Production workspace electricity"],
    ["Administrative","15,000","1,250","Phone bills, stationery, subscriptions"],
    ["Maintenance","5,000","417","Tool repairs and upkeep"],
    ["Website hosting & cloud tools","10,000","833","Post-website-launch (Q3 2026 onwards)"],
    ["Depreciation","25,000","2,083","Tools, equipment and website amortised"],
    ["TOTAL OPEX","597,000","49,750","Before tax"],
  ],
  [3000,1800,1800,2760]
),
...sp(1),
h2("4.3  Start-Up Investment"),
tbl(
  ["Item","KES","USD (approx)","Notes"],
  [
    ["Production tools & equipment","50,000","~$385","Heat guns, cutters, moulds"],
    ["Furniture & workspace","25,000","~$192","Production workspace setup"],
    ["Website development","91,000","~$700","E-commerce site + M-PESA integration"],
    ["Business registration","10,000","~$77","Government registration fees"],
    ["Initial marketing materials","15,000","~$115","Catalogue, packaging samples"],
    ["TOTAL","191,000","~$1,469","100% funded from personal savings"],
  ],
  [2800,1600,1600,3360]
),

pb(),

// ═══════════════════════════════════════
h1("5. Customer Segments"),
...sp(1),
tbl(
  ["Segment","Profile","Size","How Acquired","Revenue Contribution"],
  [
    ["Eco-Conscious Individual Consumers","Women 18–35, middle-income, Kenyan coast. Fashion-conscious, values sustainability and local craftsmanship. Purchases online and in-person.","Large — Kilifi/Mombasa urban population","Instagram, Facebook, WhatsApp, word of mouth","~35–40% of total revenue (full retail margin)"],
    ["Boutique Retail Partners","Independent fashion boutiques and gift shops along the Kenyan coast and Nairobi. Seek differentiated, ethical stock.","Growing — 2 current, target 7 by Dec 2026","In-person outreach; partner referrals","~55–60% of total revenue (high volume per order)"],
    ["Coastal Tourism Market (future)","Hotel guests, tourists and visitors to Kilifi, Mombasa, Diani, Watamu and Malindi seeking locally crafted gifts and souvenirs.","1.5M+ coastal visitors/year","Pop-ups, hotel gift shops, e-commerce","Planned from Q3 2026 (website + hotel partnerships)"],
    ["Corporate & NGO Gifting (future)","Companies and NGOs seeking branded eco-gifts aligned with sustainability values. Typically large single orders.","Emerging in Kenya","Direct B2B outreach; LinkedIn","Planned from 2027"],
  ],
  [2000,3000,1400,2000,2100]
),
...sp(1),

// ═══════════════════════════════════════
pb(),
h1("6. Financial Projections"),
...sp(1),
h2("6.1  Key Financial Assumptions"),
tbl(
  ["Assumption","Value","Rationale"],
  [
    ["Currency","KES (Kenya Shillings)","Local currency; USD equiv. at KES 130 = $1"],
    ["Revenue volume growth","25% Year 1, 20–22% Years 2–5, 15% Years 6–10","Moderate growth; aligned to market opportunity"],
    ["Price growth","6.5% per annum","Tracks Kenya inflation estimate"],
    ["Gross margin","~50–98%","COGS is only purchased inputs; plastic is free"],
    ["Salary growth","8% per year","Above inflation; reflects staff retention priority"],
    ["Tax rate","5%","Small enterprise rate (below KES 5M threshold)"],
    ["Financing","100% owner equity + retained profits","No debt, no loans required"],
    ["Starting production","310 pieces/month","200 jewellery + 65 key holders + 45 charms"],
    ["Receivable days","14 days","Boutique partners settle within 2 weeks"],
  ],
  [2800,2000,4760]
),
...sp(1),
h2("6.2  3-Year Income Statement (KES '000)"),
tbl(
  ["Line Item","Year 1 (2026)","Year 2 (2027)","Year 3 (2028)"],
  [
    ["Jewellery Revenue","639","830","1,079"],
    ["Key Holders Revenue","156","202","263"],
    ["Charms Revenue","84","108","138"],
    ["TOTAL REVENUE","879","1,140","1,479"],
    ["Direct Costs (COGS)","(22)","(24)","(25)"],
    ["GROSS PROFIT","857","1,116","1,454"],
    ["Gross Margin %","97.5%","97.9%","98.3%"],
    ["","","",""],
    ["Salaries & Wages","(528)","(570)","(692)"],
    ["Marketing","(55)","(60)","(67)"],
    ["Transport","(39)","(42)","(45)"],
    ["Utilities","(13)","(14)","(14)"],
    ["Administrative","(16)","(17)","(18)"],
    ["Subscriptions","(11)","(12)","(13)"],
    ["Depreciation","(25)","(25)","(25)"],
    ["OPERATING PROFIT","164","370","573"],
    ["Operating Margin %","18.7%","32.5%","38.7%"],
    ["Tax (5%)","(8)","(18)","(29)"],
    ["NET INCOME","156","351","544"],
    ["USD Equivalent (approx)","~$1,200","~$2,700","~$4,185"],
  ],
  [3500,2000,2000,2000]
),
...sp(1),
h2("6.3  10-Year Summary"),
tbl(
  ["Year","Revenue (KES '000)","Gross Profit (KES '000)","Operating Profit (KES '000)","Net Income (KES '000)"],
  [
    ["Year 1 — 2026","879","857","164","156"],
    ["Year 2 — 2027","1,140","1,116","370","351"],
    ["Year 3 — 2028","1,479","1,454","573","544"],
    ["Year 4 — 2029","1,900","1,874","872","828"],
    ["Year 5 — 2030","2,409","2,380","1,338","1,271"],
    ["Year 7 — 2032","3,690","3,656","2,194","2,084"],
    ["Year 10 — 2035","6,292","6,252","4,119","3,913"],
  ],
  [1600,2000,2300,2600,2460]
),
...sp(1),
p("The business is profitable from Year 1 and remains profitable throughout the 10-year projection. All growth is funded from retained profits and personal equity — no debt financing is required at any point in the model.",{italic:true}),

pb(),

// ═══════════════════════════════════════
h1("7. Growth Strategy & Milestones"),
...sp(1),
tbl(
  ["Quarter","Milestone","Investment Required (KES)"],
  [
    ["Q1 2026","Business registration; cloud accounting setup; part-time bookkeeper hired","15,000"],
    ["Q2 2026","WhatsApp Business catalogue + Instagram Shopping live; 3 new boutique partners","30,000"],
    ["Q3 2026","E-commerce website launched with M-PESA integration","91,000"],
    ["Q4 2026","National delivery operational; KES 150,000/month revenue achieved","25,000"],
    ["Q1 2027","Formal plastic collection agreements with 2+ hotels/NGOs; 500 kg/year diverted","10,000"],
    ["Q2 2027","3rd collector hired; production exceeds 500 pieces/month","30,000"],
    ["Q4 2027","Production workshop established (formal premises); capacity 800+ pieces/month","150,000"],
    ["Q2 2028","International market entry — fair-trade platforms or East Africa export","80,000"],
  ],
  [1600,5600,2160]
),
...sp(2),
box([
  p("Reformed Creations is not just a business that happens to be green. It is a business that only works because it is green. The free raw material model, the community supply chain, and the sustainability story are all one integrated system — and that system has already proven itself commercially without any outside support.",{italic:true}),
  ...sp(1),
  new Paragraph({spacing:{before:40,after:0},children:[
    new TextRun({text:"Samaa Shariff  |  Co-Founder & CEO  |  samaa@reformedcreations.co.ke",font:"Georgia",size:22,bold:true,color:MID})]}),
],LIGHT,MID),

  ]}]});

Packer.toBuffer(doc).then(buf=>{
  fs.writeFileSync(path.join(process.cwd(), "RC_Business_Model.docx"), buf);
  console.log("Doc 3 done ✓");
});