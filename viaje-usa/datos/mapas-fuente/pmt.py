# Lector mínimo de PMTiles v3 por HTTP range: baja sólo los tiles pedidos.
import struct, gzip, math, os, sys, subprocess, json, hashlib
URL='https://build.protomaps.com/20261201.pmtiles'
CACHE=os.path.join(os.path.dirname(__file__),'.cache');os.makedirs(CACHE,exist_ok=True)
def rng(off,ln):
    k=os.path.join(CACHE,'%d_%d'%(off,ln))
    if os.path.exists(k):return open(k,'rb').read()
    d=subprocess.run(['curl','-sS','-f','-m','120','-r','%d-%d'%(off,off+ln-1),URL],capture_output=True,check=True).stdout
    assert len(d)==ln,(len(d),ln)
    open(k,'wb').write(d);return d
H=rng(0,127)
assert H[:7]==b'PMTiles' and H[7]==3
(root_off,root_len,meta_off,meta_len,leaf_off,leaf_len,data_off,data_len)=struct.unpack('<8Q',H[8:72])
ic,tc,ttype=H[97],H[98],H[99]
minz,maxz=H[100],H[101]
def dec(b,c):return gzip.decompress(b) if c==2 else b
def varint(b,i):
    r=s=0
    while True:
        x=b[i];i+=1;r|=(x&0x7f)<<s;s+=7
        if x<0x80:return r,i
def parse_dir(b):
    b=dec(b,ic);i=0;n,i=varint(b,i);ids=[];l=0
    for _ in range(n):v,i=varint(b,i);l+=v;ids.append(l)
    rl=[];
    for _ in range(n):v,i=varint(b,i);rl.append(v)
    ln=[]
    for _ in range(n):v,i=varint(b,i);ln.append(v)
    of=[]
    for j in range(n):
        v,i=varint(b,i)
        of.append(of[-1]+ln[j-1] if v==0 and j>0 else v-1)
    return list(zip(ids,rl,ln,of))
def zxy2id(z,x,y):
    acc=sum(4**t for t in range(z))
    n=2**z;d=0;s=n//2;xx,yy=x,y
    while s>0:
        rx=1 if (xx&s)>0 else 0;ry=1 if (yy&s)>0 else 0
        d+=s*s*((3*rx)^ry)
        if ry==0:
            if rx==1:xx=s-1-xx;yy=s-1-yy
            xx,yy=yy,xx
        s//=2
    return acc+d
_dirs={}
def getdir(off,ln):
    k=(off,ln)
    if k not in _dirs:_dirs[k]=parse_dir(rng(off,ln))
    return _dirs[k]
def find(entries,tid):
    lo,hi=0,len(entries)-1
    while lo<=hi:
        m=(lo+hi)//2
        if entries[m][0]==tid:return entries[m]
        if entries[m][0]<tid:lo=m+1
        else:hi=m-1
    if hi>=0:
        e=entries[hi]
        if e[1]==0:return e
        if tid-e[0]<e[1]:return e
    return None
def tile(z,x,y):
    tid=zxy2id(z,x,y);off,ln=root_off,root_len
    for _ in range(4):
        e=find(getdir(off,ln),tid)
        if not e:return None
        if e[1]>0:return dec(rng(data_off+e[3],e[2]),tc)
        off,ln=leaf_off+e[3],e[2]
    return None
def lonlat2tile(lon,lat,z):
    n=2**z;x=int((lon+180)/360*n);y=int((1-math.asinh(math.tan(math.radians(lat)))/math.pi)/2*n);return x,y
if __name__=='__main__':print('zoom',minz,maxz,'tipo',ttype,'comp',ic,tc)
