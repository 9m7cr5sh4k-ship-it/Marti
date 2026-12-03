# Baja los mapas de los parques (Protomaps / OpenStreetMap) y genera viaje-usa/mapas/<parque>.json
import sys,os,math,json,re,unicodedata
sys.path.insert(0,os.path.dirname(__file__));sys.path.insert(0,os.path.join(os.path.dirname(os.path.abspath(__file__)),'..'))
import pmt, mapbox_vector_tile as MVT
from shapely.geometry import shape, box, mapping
from shapely.ops import transform
from parques import PARQUES
OUT=os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','..','mapas');os.makedirs(OUT,exist_ok=True)
Z=15;N=2**Z
def t2ll(tx,ty,px,py):
    lon=(tx+px/4096)/N*360-180
    lat=math.degrees(math.atan(math.sinh(math.pi*(1-2*(ty+py/4096)/N))));return lon,lat
def norm(s):
    s=unicodedata.normalize('NFKD',s or '').encode('ascii','ignore').decode().lower()
    s=re.sub(r"\b(the|disney's|disneys|walt|restaurant|restaurante|cafe|starring|presents)\b",' ',s)
    return re.sub(r'[^a-z0-9]+','',s)
MARG={'cw':150}
report={}
for k,P in PARQUES.items():
    zs=list(P['zonas'].values());lats=[z[1] for z in zs];lngs=[z[2] for z in zs]
    m=MARG.get(k,260)/111000.0
    S,Nn,W,E=min(lats)-m,max(lats)+m,min(lngs)-m/math.cos(math.radians(28.4)),max(lngs)+m/math.cos(math.radians(28.4))
    lat0,lng0=(S+Nn)/2,(W+E)/2;kx=111320*math.cos(math.radians(lat0));ky=110540
    proj=lambda x,y,z=None:(round((x-lng0)*kx,1),round((lat0-y)*ky,1))
    bb=box(W,S,E,Nn)
    x0,y1=pmt.lonlat2tile(W,S,Z);x1,y0=pmt.lonlat2tile(E,Nn,Z)
    layers={'water':[],'green':[],'plaza':[],'bld':[],'path':[],'road':[],'rail':[]};pois=[]
    for tx in range(x0,x1+1):
        for ty in range(y0,y1+1):
            raw=pmt.tile(Z,tx,ty)
            if not raw:continue
            d=MVT.decode(raw,default_options={'y_coord_down':True})
            for L,v in d.items():
                for f in v['features']:
                    p=f['properties'];kind=p.get('kind');g=f['geometry']
                    tgt=None
                    if L=='water' and kind in('water','fountain','canal','river','stream','basin','lake','pond','reservoir','dock'):tgt='water'
                    elif L=='landuse' and kind in('garden','grass','forest','wood','park','scrub','meadow','wetland','golf_course','village_green'):tgt='green'
                    elif L=='landuse' and kind in('pedestrian','sand','pier','plaza'):tgt='plaza'
                    elif L=='buildings' and kind in('building','building_part'):tgt='bld'
                    elif L=='roads':
                        if kind=='path':tgt='path'
                        elif kind=='rail':tgt='rail'
                        elif kind in('minor_road','other','major_road','highway'):tgt='road'
                    elif L=='pois' and p.get('name') and g['type']=='Point':
                        lon,lat=t2ll(tx,ty,*g['coordinates']);
                        if bb.contains(shape({'type':'Point','coordinates':(lon,lat)})):pois.append((p['name'],lat,lon,kind))
                        continue
                    if not tgt:continue
                    def conv(c):
                        if isinstance(c[0],(int,float)):return list(t2ll(tx,ty,c[0],c[1]))
                        return [conv(x) for x in c]
                    try:
                        geo=shape({'type':g['type'],'coordinates':conv(g['coordinates'])}).intersection(bb)
                    except Exception:continue
                    if geo.is_empty:continue
                    layers[tgt].append(transform(proj,geo))
    def path(geoms,tol,closed):
        out=[]
        def ring(cs):
            cs=list(cs)
            if len(cs)<2:return
            s='M%d %d'%(round(cs[0][0]),round(cs[0][1]));px,py=round(cs[0][0]),round(cs[0][1])
            for x,y in cs[1:]:
                x,y=round(x),round(y)
                if (x,y)==(px,py):continue
                s+='l%d %d'%(x-px,y-py);px,py=x,y
            out.append(s+('z' if closed else ''))
        for g in geoms:
            g=g.simplify(tol)
            for part in getattr(g,'geoms',[g]):
                t=part.geom_type
                if t=='Polygon':
                    if part.area<(30 if closed else 0):continue
                    ring(part.exterior.coords)
                    for i in part.interiors:ring(i.coords)
                elif t=='LineString' and not closed:ring(part.coords)
        return ''.join(out).replace('l-','l-').replace(' -','-')
    data={'w':round((E-W)*kx),'h':round((Nn-S)*ky),'lat0':lat0,'lng0':lng0,'kx':kx,'ky':ky,
      'water':path(layers['water'],1.5,True),'green':path(layers['green'],2,True),'plaza':path(layers['plaza'],1.5,True),
      'bld':path(layers['bld'],1.2,True),'path':path(layers['path'],1.5,False),'road':path(layers['road'],2,False),'rail':path(layers['rail'],2,False),
      'attr':'© OpenStreetMap · Protomaps'}
    # ubicar cada ítem en el lugar real
    idx={}
    for n,lat,lon,kind in pois:
        idx.setdefault(norm(n),(lat,lon,n))
    found={};miss=[]
    import difflib
    keys=list(idx)
    for it in P['items']:
        n=norm(it[0]);hit=idx.get(n)
        if not hit and len(n)>=7:
            c=[kk for kk in keys if len(kk)>=7 and (kk in n or n in kk)]
            if c:hit=idx[min(c,key=lambda kk:abs(len(kk)-len(n)))]
        if not hit:
            c=difflib.get_close_matches(n,keys,1,0.86)
            if c:hit=idx[c[0]]
        if hit:found[it[0]]=[round(hit[0],6),round(hit[1],6)]
        else:miss.append(it[0])
    found.pop('Rainforest Cafe (Disney Springs)',None)
    data['pos']=found
    json.dump(data,open(os.path.join(OUT,k+'.json'),'w'),ensure_ascii=False,separators=(',',':'))
    pass
    report[k]=(len(found),len(P['items']),os.path.getsize(os.path.join(OUT,k+'.json'))//1024)
    print(k,report[k],'sin ubicar:',miss[:60],flush=True)
