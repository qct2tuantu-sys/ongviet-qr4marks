import re,sys,math
def parse_pen(path):
    sp=1; paths=[]; cur=None
    for l in open(path).read().split('\n'):
        l=l.strip().rstrip(';')
        if l.startswith('SP'): sp=int(l[2:])
        elif l.startswith('PU'):
            x,y=map(int,l[2:].split()); cur=[sp,[(x,y)]]; paths.append(cur)
        elif l.startswith('PD'):
            x,y=map(int,l[2:].split()); cur[1].append((x,y))
    return paths
def rnd(v): return int(math.floor(v+1e-9))
def clip_path(pts,a,b):
    """pts in (gx,gy); returns list of subpaths (list of (lx,gy)) clipped to a<=gx<=b"""
    subs=[];cur=None
    def add(p):
        nonlocal cur
        if cur is None: cur=[]; subs.append(cur)
        if not cur or cur[-1]!=p: cur.append(p)
    for i in range(len(pts)-1):
        (x0,y0),(x1,y1)=pts[i],pts[i+1]
        if x0==x1:
            if a<=x0<=b: add((x0,y0)); add((x1,y1))
            else: cur=None
            continue
        t0,t1=(a-x0)/(x1-x0),(b-x0)/(x1-x0)
        lo,hi=max(0,min(t0,t1)),min(1,max(t0,t1))
        if lo>hi: cur=None; continue
        def at(t,bx):
            if t<=0: return (x0,y0)
            if t>=1: return (x1,y1)
            return (bx, rnd(y0+(y1-y0)*(bx-x0)/(x1-x0)))
        ta=a if (x0<x1)==True else b
        pa=at(lo,a if x0<x1 else b); pb=at(hi,b if x0<x1 else a)
        if lo>0: cur=None
        add(pa); add(pb)
        if hi<1: cur=None
    return [s for s in subs if len(s)>=2]
def convert(pen_path,n,margin=480):
    paths=parse_pen(pen_path)
    outer=paths[0][1]
    xs=[p[0] for p in outer]; ys=[p[1] for p in outer]
    xmin,xmax,ymin,ymax=min(xs),max(xs),min(ys),max(ys)
    H=xmax-xmin; L=ymax-ymin
    base=L//n; rem=L-base*n
    widths=[base]+[base+1]*(n-1) if rem==n-1 else None
    # general rule: first n-rem strips base, rest base+1 (test: rem=7,n=8)
    widths=[base]*(n-rem)+[base+1]*rem
    B=[0]
    for w in widths: B.append(B[-1]+w)
    cont=[]
    for pen,pts in paths[1:]:
        cont.append((pen,[(ymax-y, x-xmin) for x,y in pts]))
    out=[]
    for k in range(n):
        a,b=B[k],B[k+1]
        head=("U0,0 I%d,%d GF0,0; GB0000; GP; U0,0 D0,0,0,40 U "%(widths[k],H)) if k==0 else ("U0,0 I%d,%d GQ;GP; "%(widths[k],H))
        segs=[]
        for pen,pts in cont:
            for s in clip_path(pts,a,b):
                segs.append("M%d,%d K%s"%(s[0][0]-a,s[0][1],",".join("%d,%d"%(p[0]-a,p[1]) for p in s[1:])))
        out.append(head+" ".join(segs)+" U%d,0 GE; @ GR%d;"%(widths[0],widths[0]))
    return "".join(out)+"VM0;"
if __name__=='__main__':
    r=convert('/mnt/user-data/uploads/35de3d5a-penfile.txt',8)
    t=open('/mnt/user-data/uploads/ab6f028a-test_ban_tai.plt',encoding='latin-1').read().strip()
    print(len(r),len(t),r==t)
    # compare per block
    rb=r.split('GE; @ GR5637;'); tb=t.split('GE; @ GR5637;')
    for i,(x,y) in enumerate(zip(rb,tb)):
        print(i,len(x),len(y),x==y)
    open('mine.plt','w').write(r)
