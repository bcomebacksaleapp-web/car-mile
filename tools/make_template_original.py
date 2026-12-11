# Build a minimal "original form" template (FORM + MAP sheets) from the user's locked Car Mile workbook, as raw XML.
import re,zipfile,base64,sys
SRC=sys.argv[1]; OUTX=sys.argv[2]; OUTJS=sys.argv[3]
z=zipfile.ZipFile(SRC); R=lambda n:z.read(n).decode('utf8')
wbx=R('xl/workbook.xml'); rels=R('xl/_rels/workbook.xml.rels')
sheets=re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="(rId\d+)"/>',wbx)
tgt={i:t for i,t in re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"',rels)}
form=[n for n,_ in sheets if not n.startswith('Map')][-1]; mp=[n for n,_ in sheets if n.startswith('Map')][-1]
fpath='xl/'+tgt[dict(sheets)[form]]; mpath='xl/'+tgt[dict(sheets)[mp]]
srels=lambda p:R(p.replace('worksheets/','worksheets/_rels/')+'.rels')
frels=srels(fpath)
com=re.search(r'Target="\.\./(comments\d+\.xml)"',frels).group(1); vml=re.search(r'Target="\.\./drawings/(vmlDrawing\d+\.vml)"',frels).group(1)
fps=re.search(r'Target="\.\./printerSettings/(printerSettings\d+\.bin)"',frels).group(1)
mps=re.search(r'Target="\.\./printerSettings/(printerSettings\d+\.bin)"',srels(mpath)).group(1)
f=R(fpath)
def setcell(s,ref,val=None):
    m=re.search(r'<c r="'+ref+r'"( [^>]*?)?(/>|>.*?</c>)',s)
    if not m: return s
    st=re.search(r's="\d+"',m.group(1) or ''); st=' '+st.group(0) if st else ''
    return s[:m.start()]+f'<c r="{ref}"{st}/>'+s[m.end():]
for ref in ['AM1','AH5','AH6']: f=setcell(f,ref)
for r in range(10,37):
    for c in ['A','E','N','O','X']: f=setcell(f,f'{c}{r}')
f=re.sub(r'(<c r="[A-Z]+\d+"[^>]*>)(<f>[^<]*</f>)<v>[^<]*</v>',r'\1\2',f)
f=f.replace('tabSelected="1" ','')
f=re.sub(r'<selection [^>]*/>','<selection activeCell="A10" sqref="A10"/>',f)
m=R(mpath)
m=re.sub(r'<drawing r:id="rId\d+"/>','',m)
m=re.sub(r'<sheetData>.*</sheetData>','<sheetData/>',m,flags=re.S)
m=re.sub(r'<mergeCells count="\d+">.*?</mergeCells>','',m)
m=re.sub(r' topLeftCell="[^"]*"','',m); m=re.sub(r'<selection [^>]*/>','<selection activeCell="A1" sqref="A1"/>',m)
NS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
# keep only the shared strings the blank form still uses (drops names/places from the user's old weeks)
sst=R('xl/sharedStrings.xml'); items=re.findall(r'<si>.*?</si>',sst,re.S)
used=sorted(set(int(v) for v in re.findall(r't="s"[^>]*><v>(\d+)</v>',f)))
remap={o:n for n,o in enumerate(used)}
f=re.sub(r'(t="s"[^>]*><v>)(\d+)(</v>)',lambda mm:mm.group(1)+str(remap[int(mm.group(2))])+mm.group(3),f)
SST=re.sub(r'<sst ([^>]*?)count="\d+" uniqueCount="\d+">.*</sst>',lambda mm:f'<sst {mm.group(1)}count="{len(used)}" uniqueCount="{len(used)}">'+''.join(items[i] for i in used)+'</sst>',sst,flags=re.S)
files={
'[Content_Types].xml':'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>',
'_rels/.rels':R('_rels/.rels'),
'docProps/core.xml':R('docProps/core.xml'),
'docProps/app.xml':'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>',
'xl/workbook.xml':re.sub(r'<sheets>.*?</sheets>','<sheets><sheet name="FORM" sheetId="1" r:id="rId1"/><sheet name="MAP" sheetId="2" r:id="rId2"/></sheets>',re.sub(r'<definedNames>.*?</definedNames>','',re.sub(r'<mc:AlternateContent.*?</mc:AlternateContent>','',wbx,flags=re.S),flags=re.S)).replace(re.search(r'activeTab="\d+"',wbx).group(0),'activeTab="0"').replace(re.search(r'firstSheet="\d+"',wbx).group(0) if 'firstSheet' in wbx else 'zzz','firstSheet="0"'),
'xl/_rels/workbook.xml.rels':f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{NS}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="{NS}/theme" Target="theme/theme1.xml"/><Relationship Id="rId4" Type="{NS}/styles" Target="styles.xml"/><Relationship Id="rId5" Type="{NS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>',
'xl/worksheets/sheet1.xml':f,'xl/worksheets/sheet2.xml':m,
'xl/worksheets/_rels/sheet1.xml.rels':f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{NS}/printerSettings" Target="../printerSettings/printerSettings1.bin"/><Relationship Id="rId2" Type="{NS}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId3" Type="{NS}/comments" Target="../comments1.xml"/></Relationships>',
'xl/worksheets/_rels/sheet2.xml.rels':f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{NS}/printerSettings" Target="../printerSettings/printerSettings2.bin"/></Relationships>',
'xl/theme/theme1.xml':R('xl/theme/theme1.xml'),'xl/styles.xml':R('xl/styles.xml'),'xl/sharedStrings.xml':SST,
'xl/comments1.xml':R('xl/'+com),'xl/drawings/vmlDrawing1.vml':R('xl/drawings/'+vml)}
# keep the sheet's own r:id names for printerSettings/vml/comments as used inside sheet xml
ids=dict((t.split('/')[-1].split('#')[0],i) for i,t in re.findall(r'Id="(rId\d+)"[^>]*Type="[^"]*/(\w+)"',frels))
fr=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="{ids["printerSettings"]}" Type="{NS}/printerSettings" Target="../printerSettings/printerSettings1.bin"/><Relationship Id="{ids["vmlDrawing"]}" Type="{NS}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="{ids["comments"]}" Type="{NS}/comments" Target="../comments1.xml"/></Relationships>'
files['xl/worksheets/_rels/sheet1.xml.rels']=fr
mid=re.search(r'Id="(rId\d+)"[^>]*printerSettings',srels(mpath)).group(1)
files['xl/worksheets/_rels/sheet2.xml.rels']=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="{mid}" Type="{NS}/printerSettings" Target="../printerSettings/printerSettings2.bin"/></Relationships>'
with zipfile.ZipFile(OUTX,'w',zipfile.ZIP_DEFLATED) as o:
    for n,v in files.items(): o.writestr(n,v)
    o.writestr('xl/printerSettings/printerSettings1.bin',z.read('xl/printerSettings/'+fps)); o.writestr('xl/printerSettings/printerSettings2.bin',z.read('xl/printerSettings/'+mps))
b=base64.b64encode(open(OUTX,'rb').read()).decode()
open(OUTJS,'w').write('/* Original Car Mile form (locked sheet, all formulas, comment, print setup) — built by make_template_original.py */\nwindow.TEMPLATE_ORIG_B64="'+b+'";\n')
print('form from',form,'| map from',mp,'|',len(b),'b64 chars')
