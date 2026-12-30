// Real XLSX export for a standalone HTML file. No CDN, server or network call.
const XLSX_MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
function downloadWorkbook(blob,name){
  const url=URL.createObjectURL(blob),a=document.createElement('a');
  a.href=url;a.download=name;document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),10000);
}
function xlsxColumn(n){let s='';while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}return s;}
function xlsxEscape(value){
  return String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,'')
    .slice(0,32767).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
const CRC_TABLE=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0;}return t;})();
function crc32(bytes){let c=0xFFFFFFFF;for(let i=0;i<bytes.length;i++)c=CRC_TABLE[(c^bytes[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0;}
function zipStored(files){
  // Uncompressed ZIP entries are valid Office Open XML and work offline in
  // Edge, Chrome and Firefox without a third-party compression library.
  const encoder=new TextEncoder(),parts=[],central=[];let offset=0,centralLength=0;
  for(const [name,content] of files){
    const filename=encoder.encode(name),data=typeof content==='string'?encoder.encode(content):content;
    const crc=crc32(data),local=new Uint8Array(30+filename.length),lv=new DataView(local.buffer);
    lv.setUint32(0,0x04034b50,true);lv.setUint16(4,20,true);lv.setUint16(6,0x0800,true);lv.setUint16(12,0x21,true);
    lv.setUint32(14,crc,true);lv.setUint32(18,data.length,true);lv.setUint32(22,data.length,true);lv.setUint16(26,filename.length,true);local.set(filename,30);
    const header=new Uint8Array(46+filename.length),hv=new DataView(header.buffer);
    hv.setUint32(0,0x02014b50,true);hv.setUint16(4,20,true);hv.setUint16(6,20,true);hv.setUint16(8,0x0800,true);hv.setUint16(14,0x21,true);
    hv.setUint32(16,crc,true);hv.setUint32(20,data.length,true);hv.setUint32(24,data.length,true);hv.setUint16(28,filename.length,true);hv.setUint32(42,offset,true);header.set(filename,46);
    parts.push(local,data);central.push(header);centralLength+=header.length;offset+=local.length+data.length;
    if(offset>0xFFFFFFFF)throw new Error('XLSX exceeds the ZIP size limit. Export a smaller selection.');
  }
  const end=new Uint8Array(22),view=new DataView(end.buffer);
  view.setUint32(0,0x06054b50,true);view.setUint16(8,files.length,true);view.setUint16(10,files.length,true);view.setUint32(12,centralLength,true);view.setUint32(16,offset,true);
  return new Blob([...parts,...central,end],{type:XLSX_MIME});
}
function buildFilteredWorkbook(columns,rows,styles){
  if(rows.length>1048575)throw new Error('Too many rows for one Excel sheet. Select fewer rows.');
  const ns='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',last=xlsxColumn(columns.length),extent=`A1:${last}${rows.length+1}`;
  const xml=[`<worksheet ${ns}><dimension ref="${extent}"/><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane xSplit="4" ySplit="1" topLeftCell="E2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="22"/><cols>`];
  columns.forEach((c,j)=>xml.push(`<col min="${j+1}" max="${j+1}" width="${c.width}" customWidth="1"/>`));
  xml.push('</cols><sheetData><row r="1" ht="30" customHeight="1">');
  columns.forEach((c,j)=>xml.push(`<c r="${xlsxColumn(j+1)}1" s="${c.source==='M3'?1:2}" t="inlineStr"><is><t>${xlsxEscape(c.label)}</t></is></c>`));
  xml.push('</row>');
  for(let n=0;n<rows.length;n++){
    const row=rows[n],r=n+2;
    const lines=Math.max(1,...columns.map((c,j)=>c.type==='text'?Math.ceil(String(row[j]??'').length/Math.max(8,c.width-2)):1));
    xml.push(`<row r="${r}" ht="${Math.min(409,Math.max(22,lines*14))}" customHeight="1">`);
    columns.forEach((c,j)=>{
      let value=row[j],style=c.source==='M3'?3:4;const address=xlsxColumn(j+1)+r;
      if(value!==null && value!==undefined && value!=='' && c.type==='date'){
        const [y,m,d]=String(value).split('-').map(Number);value=(Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/86400000;style=5;
      }else if(value!==null && value!==undefined && value!=='' && c.type==='time'){
        const [h,m,s]=String(value).split(':').map(Number);value=(h*3600+m*60+s)/86400;style=6;
      }else if(c.type==='number' && typeof value==='number')style=Number.isInteger(value)?(c.source==='M3'?7:8):(c.source==='M3'?9:10);
      if(value===null || value===undefined || value==='')xml.push(`<c r="${address}" s="${style}"/>`);
      else if(typeof value==='number' && Number.isFinite(value))xml.push(`<c r="${address}" s="${style}"><v>${value}</v></c>`);
      else xml.push(`<c r="${address}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${xlsxEscape(value)}</t></is></c>`);
    });
    xml.push('</row>');
  }
  xml.push(`</sheetData><autoFilter ref="${extent}"/></worksheet>`);
  const files=[
    ['[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
    ['_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml',`<workbook ${ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Dashboard" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
    ['xl/styles.xml',styles],['xl/worksheets/sheet1.xml',xml.join('')]
  ];return zipStored(files);
}
