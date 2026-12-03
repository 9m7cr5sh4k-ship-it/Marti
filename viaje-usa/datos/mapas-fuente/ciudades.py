# Mapas de Orlando, Miami y Nueva York (Protomaps / OpenStreetMap), en pedazos de una tesela z13 cada uno.
import sys,os,math,json
from concurrent.futures import ThreadPoolExecutor
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
import pmt, mapbox_vector_tile as MVT
from shapely.geometry import shape, box
from shapely import transform as stf
OUT=sys.argv[1] if len(sys.argv)>1 else os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','..','mapas')
REG={'orl':[(28.30,-81.62,28.62,-81.30)],
     'mia':[(25.60,-80.45,26.03,-80.11),(26.13,-80.34,26.17,-80.30)],
     'nyc':[(40.565,-74.05,40.88,-73.90)]}
def t2ll(z,tx,ty,px,py):
    n=2**z;lon=(tx+px/4096)/n*360-180;lat=math.degrees(math.atan(math.sinh(math.pi*(1-2*(ty+py/4096)/n))));return lon,lat
def tbox(z,x,y):
    w,n_=t2ll(z,x,y,0,0);e,s=t2ll(z,x,y,4096,4096);return box(w,s,e,n_)
def classify(L,kind,cid,zoom):
    if L=='water' and kind in('water','lake','river','canal','basin','reservoir','ocean','bay','pond','stream','dock','lagoon','strait','swimming_pool'):return None if kind=='swimming_pool' else 'water'
    if L=='landuse' and kind in('park','garden','forest','wood','nature_reserve','golf_course','grass','meadow','scrub','wetland','cemetery','national_park','protected_area','village_green','playground','recreation_ground'):return 'green'
    if L=='landuse' and kind in('pedestrian','beach','sand','pier','plaza'):return 'plaza'
    if L=='roads':
        if kind=='highway':return 'hwy'
        if kind=='major_road':return 'major'
        if zoom>=14 and kind=='minor_road':return 'minor'
        if zoom>=14 and kind=='path' and cid=='nyc':return 'path'
        if kind=='rail':return 'rail'
    return None
def fetch(args):
    z,x,y=args
    for i in range(4):
        try:return (z,x,y,pmt.tile(z,x,y))
        except Exception as e:err=e
    print('falló',z,x,y,err,flush=True);return (z,x,y,None)
def build(cid):
    regs=REG[cid];lat0=sum((r[0]+r[2])/2 for r in regs[:1]);lng0=(regs[0][1]+regs[0][3])/2
    kx=111320*math.cos(math.radians(lat0));ky=110540
    proj=lambda a:[[round((p[0]-lng0)*kx),round((lat0-p[1])*ky)] for p in a]
    def P(g):return stf(g,lambda a:__import__('numpy').array([[(p[0]-lng0)*kx,(lat0-p[1])*ky] for p in a]))
    def enc(geoms,tol,closed,minA=0):
        out=[]
        for g in geoms:
            g=g.simplify(tol)
            for part in getattr(g,'geoms',[g]):
                rings=[]
                if part.geom_type=='Polygon':
                    if part.area<minA:continue
                    rings=[part.exterior.coords]+[i.coords for i in part.interiors]
                elif part.geom_type=='LineString' and not closed:rings=[part.coords]
                for cs in rings:
                    cs=list(cs)
                    if len(cs)<2:continue
                    px,py=round(cs[0][0]),round(cs[0][1]);s='M%d %d'%(px,py)
                    for x,y in cs[1:]:
                        x,y=round(x),round(y)
                        if (x,y)==(px,py):continue
                        s+='l%d %d'%(x-px,y-py);px,py=x,y
                    out.append(s+('z' if closed else ''))
        return ''.join(out)
    def tiles(z):
        ts=set()
        for (s,w,n,e) in regs:
            x0,y1=pmt.lonlat2tile(w,s,z);x1,y0=pmt.lonlat2tile(e,n,z)
            ts|={(z,x,y) for x in range(x0,x1+1) for y in range(y0,y1+1)}
        return sorted(ts)
    def collect(z,x,y,raw,bucket,labels,zoom):
        if not raw:return
        bb=tbox(z,x,y);d=MVT.decode(raw,default_options={'y_coord_down':True})
        for L,v in d.items():
            for f in v['features']:
                p=f['properties'];g=f['geometry'];kind=p.get('kind')
                if L=='places' and g['type']=='Point' and p.get('name') and kind in('neighbourhood','locality','macrohood','borough','city','town','suburb'):
                    lon,lat=t2ll(z,x,y,*g['coordinates'])
                    if bb.contains(shape({'type':'Point','coordinates':(lon,lat)})):
                        q=proj([(lon,lat)])[0];labels.append([p['name'],q[0],q[1],kind,p.get('min_zoom',99)])
                    continue
                c=classify(L,kind,cid,zoom)
                if not c:continue
                def conv(cc):
                    if isinstance(cc[0],(int,float)):return list(t2ll(z,x,y,cc[0],cc[1]))
                    return [conv(t) for t in cc]
                try:gg=shape({'type':g['type'],'coordinates':conv(g['coordinates'])}).intersection(bb)
                except Exception:continue
                if gg.is_empty:continue
                bucket.setdefault(c,[]).append(P(gg))
    os.makedirs(os.path.join(OUT,cid),exist_ok=True)
    # pedazos de detalle: teselas z14 agrupadas en su tesela z13
    T=tiles(14);chunks={}
    with ThreadPoolExecutor(8) as ex:
        for z,x,y,raw in ex.map(fetch,T):
            k=(x//2,y//2);b=chunks.setdefault(k,({},[]));collect(z,x,y,raw,b[0],b[1],14)
    idx={};tot=0
    for (cx,cy),(b,labels) in chunks.items():
        bb=tbox(13,cx,cy).bounds;pb=proj([(bb[0],bb[3]),(bb[2],bb[1])])
        data={k:enc(b.get(k,[]),t,cl,ma) for k,t,cl,ma in [('water',3,True,150),('green',4,True,400),('plaza',3,True,100),('hwy',4,False,0),('major',3,False,0),('minor',2.5,False,0),('path',2,False,0),('rail',4,False,0)]}
        data['lab']=[l[:4] for l in labels]
        if not any(data[k] for k in data if k!='lab'):continue
        fn='%d_%d.json'%(cx,cy);s=json.dumps(data,ensure_ascii=False,separators=(',',':'));open(os.path.join(OUT,cid,fn),'w').write(s);tot+=len(s)
        idx['%d_%d'%(cx,cy)]=[pb[0][0],pb[0][1],pb[1][0],pb[1][1]]
    # vista general
    b={};labels=[]
    with ThreadPoolExecutor(8) as ex:
        for z,x,y,raw in ex.map(fetch,tiles(11)):collect(z,x,y,raw,b,labels,11)
    ov={k:enc(b.get(k,[]),t,cl,ma) for k,t,cl,ma in [('water',40,True,60000),('green',50,True,250000),('hwy',25,False,0),('major',45,False,0)]}
    ov['lab']=[l[:4] for l in labels if l[3] in('locality','city','town','borough','macrohood','neighbourhood','suburb')]
    meta={'lat0':lat0,'lng0':lng0,'kx':kx,'ky':ky,'ch':idx,'ov':ov}
    s=json.dumps(meta,ensure_ascii=False,separators=(',',':'));open(os.path.join(OUT,cid,'index.json'),'w').write(s)
    print(cid,'pedazos',len(idx),'detalle KB',tot//1024,'índice+general KB',len(s)//1024,flush=True)
for c in (sys.argv[2].split(',') if len(sys.argv)>2 else REG):build(c)
