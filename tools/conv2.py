import math,sys
sys.path.insert(0,'/tmp/an2');sys.path.insert(0,'/tmp/an')
from ref2 import *
def clip(pts,a,b):
    out="";sub=[]
    def push(x,y):
        if sub and sub[-1]==(x,y):return
        sub.append((x,y))
    def flush():
        nonlocal out,sub
        if len(sub)>=2:
            s="M%d,%d K"%(sub[0][0]-a,sub[0][1])+",".join("%d,%d"%(x-a,y) for x,y in sub[1:])
            out=(out+" " if out else "")+s
        sub=[]
    for i in range(len(pts)-1):
        x0,y0=pts[i];x1,y1=pts[i+1]
        if x0==x1:
            if a<=x0<=b: push(x0,y0);push(x1,y1)
            else: flush()
        else:
            t0=(a-x0)/(x1-x0);t1=(b-x0)/(x1-x0)
            lo,hi=(t0,t1) if t0<t1 else (t1,t0)
            lo=max(lo,0);hi=min(hi,1)
            if lo>hi: flush()
            else:
                fwd=x0<x1
                if lo<=0: pa=(x0,y0)
                elif lo>=1: pa=(x1,y1)
                else:
                    axx=a if fwd else b; pa=(axx,math.floor(y0+(y1-y0)*(axx-x0)/(x1-x0)+1e-9))
                if hi<=0: pb=(x0,y0)
                elif hi>=1: pb=(x1,y1)
                else:
                    bxx=b if fwd else a; pb=(bxx,math.floor(y0+(y1-y0)*(bxx-x0)/(x1-x0)+1e-9))
                if lo>0: flush()
                push(*pa);push(*pb)
                if hi<1: flush()
    flush(); return out
def inter(a,b): return not(a[1]<b[0] or a[0]>b[1] or a[3]<b[2] or a[2]>b[3])
def build(P,n,bc=0):
    circ,rect,arrow,other=classify(P)
    # marks: circles with the most common diameter
    from collections import Counter
    marks=[]
    if circ:
        d=Counter((bb(P[i][1])[1]-bb(P[i][1])[0]) for i in circ).most_common(1)[0][0]
        marks=[i for i in circ if abs((bb(P[i][1])[1]-bb(P[i][1])[0])-d)<=2]
    mc=[((bb(P[i][1])[0]+bb(P[i][1])[1])//2,(bb(P[i][1])[2]+bb(P[i][1])[3])//2) for i in marks]
    cont=[i for i in other]
    frame=None
    if rect:
        cb=[bb(P[i][1]) for i in cont]
        for r in sorted(rect,key=lambda i:-(bb(P[i][1])[1]-bb(P[i][1])[0])*(bb(P[i][1])[3]-bb(P[i][1])[2])):
            R=bb(P[r][1])
            if all(R[0]<=c[0] and c[1]<=R[1] and R[2]<=c[2] and c[3]<=R[3] for c in cb) or True:
                frame=r;break
    if frame is not None:
        F=bb(P[frame][1])
        cont=[i for i in cont if inter(bb(P[i][1]),F)]
        fx0,fx1,fy0,fy1=F
    else:
        allb=[bb(P[i][1]) for i in cont]
        if len(mc)>=2:
            fx0=min(x for x,y in mc)+480;fx1=max(x for x,y in mc)-480;fy0=min(y for x,y in mc)+480;fy1=max(y for x,y in mc)-480
        else:
            fx0=min(b[0] for b in allb);fx1=max(b[1] for b in allb);fy0=min(b[2] for b in allb);fy1=max(b[3] for b in allb)
    if len(mc)>=2:
        ox0=min(x for x,y in mc);ox1=max(x for x,y in mc);oy0=min(y for x,y in mc);oy1=max(y for x,y in mc)
    else:
        ox0,ox1,oy0,oy1=fx0-480,fx1+480,fy0-480,fy1+480
    for i in arrow:
        a=bb(P[i][1]);ox0=min(ox0,a[0]);ox1=max(ox1,a[1]);oy0=min(oy0,a[2]);oy1=max(oy1,a[3])
    ox0=min(ox0,fx0);ox1=max(ox1,fx1);oy0=min(oy0,fy0);oy1=max(oy1,fy1)
    return dict(P=P,cont=cont,arrow=arrow,mc=mc,frame=(fx0,fx1,fy0,fy1),outer=(ox0,ox1,oy0,oy1))
def plt(B,n,bc=0,copies=1,gap_mm=0,mode=0,ins=False):
    P=B['P'];ox0,ox1,oy0,oy1=B['outer'];fx0,fx1,fy0,fy1=B['frame']
    hH=ox1-ox0;ll=oy1-oy0
    base=ll//n;rem=ll-base*n
    widths=[base if k<n-rem else base+1 for k in range(n)]
    bnd=[0]
    for w in widths:bnd.append(bnd[-1]+w)
    conv=lambda pts:[(oy1-y,x-ox0) for x,y in pts]
    cp=[list(P[i][1]) for i in B['cont']]
    if mode!=0 or ins:
        import order as O
        o,rv=O.order(cp,mode,ins,band_w=base,feed_org=oy1)
        cp=[(cp[i][::-1] if rv[i] else cp[i]) for i in o]
    G=[conv(p) for p in cp]
    G.append(conv([(fx0,fy0),(fx1,fy0),(fx1,fy1),(fx0,fy1),(fx0,fy0)]))
    G+=[conv(P[i][1]) for i in B['arrow']]
    out=""
    for k in range(n):
        strip=""
        for g in G:
            r=clip(g,bnd[k],bnd[k+1])
            if r: strip=(strip+" " if strip else "")+r
        out+=("U0,0 I%d,%d GF0,0; GB%04d; GP; U0,0 D0,0,0,40 U "%(widths[k],hH,bc)) if k==0 else ("U0,0 I%d,%d GQ;GP; "%(widths[k],hH))
        if k==n-1 and copies>=2:
            cg=widths[0]+int(gap_mm*40)
            out+=strip+" U%d,0 GE;U%d,0 @ GR%d;GC%d,0;"%(widths[0],cg,cg,copies)
        else:
            out+=strip+" U%d,0 GE; @ GR%d;"%(widths[0],widths[0])
    return out+"VM0;"
if __name__=='__main__':
    P=parse_raw('/mnt/user-data/uploads/60aa3d4e-file_tho.plt')
    B=build(P,8)
    print(B['frame'],B['outer'],len(B['cont']),len(B['mc']))
    out=plt(B,8)
    exp=open('/mnt/user-data/uploads/ab6f028a-test_ban_tai.plt').read()
    print(out==exp,len(out),len(exp))
