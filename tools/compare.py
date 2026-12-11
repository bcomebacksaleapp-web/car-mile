# Compare a Car Mile Form workbook week (data sheet + map sheet) against the original form template.
import openpyxl,zipfile,re,sys
from PIL import Image
import io
def sheetinfo(fn,sn):
    ws=openpyxl.load_workbook(fn)[sn]
    cells={}
    for r in ws.iter_rows(min_row=1,max_row=60,max_col=59):
        for c in r:
            if type(c).__name__=='MergedCell': continue
            v=c.value
            cells[c.coordinate]=dict(formula=v if isinstance(v,str) and v.startswith('=') else None,
              text=v if isinstance(v,str) and not v.startswith('=') else None,
              font=(c.font.name,c.font.sz,bool(c.font.b),bool(c.font.u)),fmt=c.number_format,
              align=(c.alignment.horizontal,c.alignment.vertical,bool(c.alignment.wrap_text),bool(c.alignment.shrink_to_fit)),
              border=tuple(getattr(c.border,s).style for s in ('left','right','top','bottom')),
              fill=c.fill.fgColor.rgb if c.fill and c.fill.fill_type else None,locked=c.protection.locked)
    ps=ws.page_setup;pm=ws.page_margins
    return ws,dict(
      protect=('ON' if ws.protection.sheet else 'OFF'),
      paper=ps.paperSize,orient=ps.orientation,scale=ps.scale or 100,
      fit=(ws.sheet_properties.pageSetUpPr.fitToPage if ws.sheet_properties.pageSetUpPr else None),
      margins=tuple(round(x or 0,3) for x in (pm.left,pm.right,pm.top,pm.bottom,pm.header,pm.footer)),
      printarea=re.sub(r"^'.*?'!",'',ws.print_area or '') or '(none)',hcenter=ws.print_options.horizontalCentered,
      cols={k:round(v.width,2) for k,v in ws.column_dimensions.items() if v.width},
      rows={k:round(v.height,2) for k,v in ws.row_dimensions.items() if v.height and k<=60},
      merges=set(str(m) for m in ws.merged_cells.ranges if m.min_row<=60),
      comments=sum(1 for r in ws.iter_rows(max_row=60) for c in r if c.comment),
      cells=cells)
def mapinfo(fn,sn):
    ws=openpyxl.load_workbook(fn)[sn]
    ims=[]
    for im in ws._images:
        a=im.anchor
        try: w,h=Image.open(io.BytesIO(im._data())).size; fmt=Image.open(io.BytesIO(im._data())).format
        except Exception: w=h=fmt=None
        ext=a.ext if hasattr(a,'ext') and a.ext else None
        ims.append(dict(anchor=type(a).__name__,px=(w,h),fmt=fmt))
    ps=ws.page_setup
    return dict(scale=ps.scale or 100,paper=ps.paperSize,orient=ps.orientation,printarea=re.sub(r"^'.*?'!",'',ws.print_area or '') or '(none)',
       cols={k:round(v.width,2) for k,v in ws.column_dimensions.items() if v.width},
       rowh=sorted(set(round(v.height,2) for k,v in ws.row_dimensions.items() if v.height)),
       images=len(ims),anchors=sorted(set(i['anchor'] for i in ims)),imgpx=sorted(set(i['px'] for i in ims)),imgfmt=sorted(set(str(i['fmt']) for i in ims)))
def compare(ref,refsn,refmap,tst,tstsn,tstmap):
    out=[]
    _,a=sheetinfo(ref,refsn);_,b=sheetinfo(tst,tstsn)
    def add(area,item,o,t,note=''):
        out.append([area,item,str(o),str(t),'ตรงกัน' if o==t else 'ต่าง',note])
    add('ฟอร์ม','Protect sheet (ล็อกชีต)',a['protect'],b['protect'],'ล็อกปิด = แก้เซลล์ที่ล็อกได้ทุกช่อง')
    lk=[k for k in a['cells'] if k in b['cells'] and a['cells'][k]['locked']!=b['cells'][k]['locked']]
    add('ฟอร์ม','เซลล์ที่สถานะ Lock ต่างจากต้นฉบับ',0,len(lk),', '.join(lk[:10]))
    fa={k:v['formula'] for k,v in a['cells'].items() if v['formula']}; fb={k:v['formula'] for k,v in b['cells'].items() if v['formula']}
    add('ฟอร์ม','จำนวนเซลล์สูตร',len(fa),len(fb))
    miss=[k for k in fa if fb.get(k)!=fa[k]]
    add('ฟอร์ม','สูตรที่หาย/ไม่ตรง',0,len(miss),'; '.join(f'{k} ต้นฉบับ {fa[k]} → {fb.get(k)}' for k in miss[:5]))
    extra=[k for k in fb if k not in fa]; add('ฟอร์ม','สูตรเกินมา',0,len(extra),', '.join(extra[:10]))
    lt=[k for k in a['cells'] if k in b['cells'] and a['cells'][k]['locked'] and a['cells'][k]['text']!=b['cells'][k]['text'] and k not in ('AM1',)]
    add('ฟอร์ม','ข้อความหัวฟอร์ม (ช่องล็อก) ต่าง',0,len(lt),'; '.join(f"{k}:{a['cells'][k]['text']!r}→{b['cells'][k]['text']!r}" for k in lt[:5]))
    for p,lab in [('font','ฟอนต์/ขนาด'),('fmt','รูปแบบตัวเลข/วันที่'),('align','การจัดตำแหน่ง'),('border','เส้นขอบ'),('fill','สีพื้น')]:
        d=[k for k in a['cells'] if k in b['cells'] and a['cells'][k][p]!=b['cells'][k][p]]
        add('ฟอร์ม',f'เซลล์ที่{lab}ต่าง',0,len(d),', '.join(d[:10]))
    dc=[k for k in set(a['cols'])|set(b['cols']) if a['cols'].get(k)!=b['cols'].get(k)]
    add('ฟอร์ม','ความกว้างคอลัมน์ต่าง',0,len(dc),', '.join(f"{k}:{a['cols'].get(k)}→{b['cols'].get(k)}" for k in sorted(dc)[:6]))
    dr=[k for k in set(a['rows'])|set(b['rows']) if a['rows'].get(k)!=b['rows'].get(k)]
    add('ฟอร์ม','ความสูงแถว (1-60) ต่าง',0,len(dr),', '.join(f"{k}:{a['rows'].get(k)}→{b['rows'].get(k)}" for k in sorted(dr)[:6]))
    add('ฟอร์ม','Merge cells ต่าง',0,len(a['merges']^b['merges']),', '.join(sorted(a['merges']^b['merges'])[:6]))
    add('ฟอร์ม','Comment ในฟอร์ม',a['comments'],b['comments'])
    for k,lab,note in [('paper','ขนาดกระดาษ',''),('orient','แนวกระดาษ',''),('scale','สเกลพิมพ์ (%)','ต่าง = PDF ย่อ/ขยาย ตำแหน่งเลื่อน'),('fit','Fit to page',''),('margins','ขอบกระดาษ (L,R,T,B,H,F)',''),('printarea','Print area','ต่าง = ขอบเขตหน้า PDF เปลี่ยน'),('hcenter','จัดกึ่งกลางแนวนอน','')]:
        add('Print/PDF',lab,a[k],b[k],note)
    ma=mapinfo(ref,refmap); mb=mapinfo(tst,tstmap)
    for k,lab in [('scale','สเกลพิมพ์ Map (%)'),('paper','กระดาษ Map'),('cols','ความกว้างคอลัมน์ Map'),('rowh','ความสูงแถว Map'),('anchors','วิธียึดรูป (anchor)'),('imgfmt','ชนิดไฟล์รูป'),('imgpx','ความละเอียดรูป (px)')]:
        add('หน้าแผนที่',lab,ma[k],mb[k])
    add('หน้าแผนที่','จำนวนรูป',ma['images'],mb['images'],'ขึ้นกับจำนวนเที่ยว (ไม่ต้องเท่ากัน)')
    return out
if __name__=='__main__':
    print(compare(*sys.argv[1:7]))
