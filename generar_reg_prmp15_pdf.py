from pathlib import Path
import re, unicodedata, io, traceback, sys
import pymupdf as fitz
from docx import Document
from docx.table import _Cell
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from PIL import Image
BASE=Path(__file__).resolve().parent

def norm(s): return re.sub(r'[^a-z0-9]+',' ',unicodedata.normalize('NFD',s).encode('ascii','ignore').decode().lower()).strip()
def parse(path):
 sources=[]; common={}; current=None; label=''; signature=None
 with fitz.open(path) as pdf:
  order=re.search(r'#\s*(\d+)',pdf[0].get_text()).group(1)
  for page in pdf:
   lines=[]
   for b in page.get_text('dict')['blocks']:
    for l in b.get('lines',[]):
     s=''.join(x['text'] for x in l['spans']).strip(); r=fitz.Rect(l['bbox'])
     if s and 35<r.y0<page.rect.height-45: lines.append((r,s))
   marks=[]
   for d in page.get_drawings():
    r=d['rect']; f=d.get('fill')
    if f and r.x0<42 and 4<r.width<12 and 4<r.height<12 and f[0]<.2 and (f[2]>.8 or f[1]>.6): marks.append(r)
   events=[(r.y0,0,r,s) for r,s in lines]
   for im in page.get_image_info():
    r=fitz.Rect(im['bbox'])
    if r.width>65 and r.height>20 and r.y0>35 and r.y1<page.rect.height-45: events.append((r.y0,1,r,''))
   for _,kind,r,s in sorted(events,key=lambda x:(x[0],x[1])):
    if kind:
     data=page.get_pixmap(matrix=fitz.Matrix(2,2),clip=r).tobytes('png')
     if label=='firma del poe': signature=data
     elif current and not label.startswith('informacion de orden'): current['photos'].append((data,title))
     continue
    if re.fullmatch(r'\d{3,4}-DIT-\d+',s,re.I):
     current={'code':s,'fields':{},'responses':{},'photos':[]}; sources.append(current); label=''; continue
    if s.startswith(('Rellenado por','Firmado por','No hay ningún','No se ha dado')):
     if label=='fecha' and s.startswith('Rellenado por') and not common.get('hora'):
      m=re.search(r'\b(\d{1,2}:\d{2})\b',s)
      if m: common['hora']=m.group(1)
     label=''; continue
    if norm(s).startswith(('informacion de orden de trabajo','historial de orden')): label='informacion de orden'; continue
    if label=='informacion de orden': continue
    if s.startswith('(') and current: current['description']=s.strip('()'); continue
    if label=='fecha' and re.match(r'^\d{1,2}/\d{1,2}/\d{4}',s):
     m=re.match(r'(\d{1,2}/\d{1,2}/\d{4})(?:,?\s+(\d{1,2}:\d{2}))?',s)
     common['fecha']=m.group(1)
     if m.group(2): common['hora']=m.group(2)
     continue
    if ':' in s and r.x0<40:
     a,b=s.split(':',1); label=norm(a); title=a.strip(); value=b.strip(' :')
     if value and current: current['fields'][label]=value
     continue
    if not label: continue
    selected=any(abs((m.y0+m.y1-r.y0-r.y1)/2)<5 and r.x0>m.x1 for m in marks)
    if selected and current: current['responses'][label]=s
    elif r.x0<40 and not s.startswith('Ingrese'):
     if label in ('fecha','nombre del poe','global id','unidad operativa'): common[label]=s
     elif current and label not in current['fields']: current['fields'][label]=s
  shared={}
 for src in sources:
  for k,v in src['fields'].items():
   if 'detector de radiacion utilizado' in k or k in ('fecha calibracion','fecha de calibracion','vencimiento calibracion','vencimiento de calibracion'): shared[k.replace(' de calibracion',' calibracion')]=v
 for src in sources:
  for k,v in shared.items(): src['fields'].setdefault(k,v)
 return order,sources,common,signature

def make(order,s,common,signature,out,template):
 d=Document(template); t=d.tables[1]; f=s['fields']; a=s['responses']
 def c(r,j): return _Cell(t.rows[r]._tr.tc_lst[j],t)
 def put(r,j,v,replace=None):
  if not v:return
  p=c(r,j).paragraphs[0]
  if replace and replace in p.text and not any(replace in run.text for run in p.runs):
   full=p.text.replace(replace,v); p.runs[0].text=full
   for run in p.runs[1:]:run.text=''
   return
  if replace:
   for run in p.runs:
    if replace in run.text: run.text=run.text.replace(replace,v); return
  run=p.add_run((' ' if p.text.strip() else '')+v); run.font.name='Arial';run.font.size=Pt(8)
 def mark(r,j,v='✓'):
  p=c(r,j).paragraphs[0];p.alignment=1;run=p.add_run(v);run.font.name='Segoe UI Symbol';run.font.size=Pt(9);run.bold=True
  if v=='X':run.font.color.rgb=RGBColor(255,0,0)
 def val(k):return f.get(k,'')
 def status(k):
  v=norm(a.get(k,''))
  if not v:return ''
  if v in ('n a','n d'):return 'N'
  return 'X' if v.startswith(('no','malo','falla','alerta')) else '✓'
 def group(r,items,ev=None):
  bad=[]; seen=[]
  for k,j in items:
   v=status(k)
   if v:mark(r,j,v);seen.append(v)
   if v=='X':bad.append(k)
  if ev and bad:mark(ev,5,'X');put(ev,6,'No funcional: '+', '.join(bad))
  elif ev and seen and all(v=='✓' for v in seen):mark(ev,3)
 put(0,0,common.get('fecha',''),'___/___/____');put(0,2,order);put(0,3,s['code'][:3]);put(0,1,common.get('hora',''),'________')
 put(2,0,common.get('nombre del poe',''));put(2,2,common.get('global id',''));put(3,0,common.get('unidad operativa',''))
 if signature:
  p=c(3,2).paragraphs[0];p.alignment=1;p.add_run().add_picture(io.BytesIO(signature),height=Inches(.45))
 mark(5,2);code=s['code'].replace('-DIT-','-DX-');put(5,3,code);put(5,4,val('fabricante'));put(5,5,val('modelo'));put(7,0,val('isotopo'));put(7,1,val('serie'));put(7,2,val('actividad inicial mci'),'________mCi');put(7,3,val('fecha actividad inicial'),'___/___/____')
 access=norm(a.get('accesos','')); cols={'andamio':3,'plataforma':5,'suelo':7,'bunker':11}
 if access in cols:mark(9,cols[access])
 else:
  for k,j in cols.items():
   if status(k):mark(9,j,status(k))
 ev=norm(a.get('evaluacion',''))
 if ev=='no apto':mark(9,9,'X');mark(10,5,'X')
 elif ev in ('apto','aprobado'):mark(10,3)
 group(11,[('obturador',3),('tornillos de porta fuente',5),('soporte',7),('sello de seguridad',9)],12)
 group(13,[('limpiar la fuente',3),('limpiar detector',5),('limpieza de area estacion de trabajo',7),('limpieza de area estacion de trabajo',9)]);mark(14,3)
 group(15,[('candado',3)],16)
 sec=norm(a.get('seguridad fisica','')); sc={'cadena':5,'jaula':7,'sin seguridad':9}
 if sec in sc:mark(15,sc[sec],'X' if sec=='sin seguridad' else '✓')
 group(17,[('letreros',3),('cintas',5),('barreras pedestales y cadenas',7)],18)
 group(19,[('riesgo de radiacion',3),('identificacion de fuente',5)],20)
 av=norm(a.get('amortiguador de vibraciones',''))
 if av=='instalado':mark(21,7)
 elif av=='no instalado':mark(21,9,'X')
 put(24,6,'Fuente abierta; sin prueba de cierre.' if 'fuente esta abierta' in norm(a.get('prueba de obturador','')) else a.get('prueba de obturador',''))
 put(26,1,val('tasa de dosis superficial'));put(26,2,val('tasa de dosis a 1 metro'));put(26,3,val('observaciones generales'))
 if val('marca del detector de radiacion utilizado'):put(27,1,'Detector de radiación')
 put(27,3,val('marca del detector de radiacion utilizado'));put(27,5,val('modelo del detector de radiacion utilizado'));put(27,6,val('numero de serie del detector de radiacion utilizado'));put(28,0,val('fecha calibracion'),'__/___/____');put(28,1,val('vencimiento calibracion'),'___/___/____')
 put(28,2,val('coordenadas'))
 # Compactar únicamente el espacio de párrafos para mantener la nota en el registro.
 for row in t.rows:
  for cell in row.cells:
   for p in cell.paragraphs:
    p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=0.90
 for p in list(d.paragraphs):
  if not p.text.strip() and p._p.getprevious() is not None and p._p.getprevious().tag.endswith('}tbl'):
   p._p.getparent().remove(p._p)
 for start in range(0,len(s['photos']),4):
  p=d.add_paragraph('EVIDENCIA FOTOGRÁFICA – '+code);p.paragraph_format.page_break_before=True;p.alignment=1;p.paragraph_format.space_after=Pt(4)
  tab=d.add_table(rows=2,cols=2);tab.alignment=WD_TABLE_ALIGNMENT.CENTER
  sec2=d.sections[-1];w=(sec2.page_width-sec2.left_margin-sec2.right_margin)/914400/2-.18;h=(sec2.page_height-sec2.top_margin-sec2.bottom_margin)/914400/2-1.05
  for i,(data,title) in enumerate(s['photos'][start:start+4]):
   cell=tab.cell(i//2,i%2);p=cell.paragraphs[0];p.alignment=1;p.paragraph_format.space_after=Pt(0)
   im=Image.open(io.BytesIO(data));scale=min(w/im.width,h/im.height);p.add_run().add_picture(io.BytesIO(data),width=Inches(im.width*scale),height=Inches(im.height*scale));p=cell.add_paragraph(title);p.alignment=1;p.paragraph_format.space_after=Pt(3)

 out.mkdir(exist_ok=True);dest=out/f'REG-PRMP-15_{order}_{code}.docx';d.save(dest);return dest

def main():
 if len(sys.argv)!=4:
  print('Uso: python generar_reg_prmp15_pdf.py <pdf> <plantilla.docx> <carpeta_salida>'); sys.exit(1)
 pdf_path,template,outdir=sys.argv[1:4]
 out=Path(outdir)
 try:
  order,sources,common,sig=parse(pdf_path)
  print('Orden:',order,'Fuentes:',[s['code'] for s in sources])
  for s in sources:
   dest=make(order,s,common,sig,out,template)
   print('Generado:',dest,'fotos:',len(s['photos']))
 except Exception:
  traceback.print_exc(); sys.exit(1)

if __name__=='__main__': main()
