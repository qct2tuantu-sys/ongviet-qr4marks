import re,sys
MARGIN=480
def parse_hpgl(txt):
    polys=[];pen=1;cur=None
    for cmd in txt.replace('\r','').replace('\n','').split(';'):
        cmd=cmd.strip()
        if not cmd: continue
        c=cmd[:2].upper(); rest=cmd[2:]
        if c=='SP': pen=int(rest or 0); cur=None
        elif c in('PU','PD'):
            nums=[int(float(n)) for n in re.split(r'[\s,]+',rest.strip()) if n!='']
            pts=list(zip(nums[0::2],nums[1::2]))
            if c=='PU':
                cur=None
                if pts: cur=[pen,[pts[-1]]]; polys.append(cur)
            else:
                if cur is None: continue
                cur[1].extend(pts)
    return [(p,pts) for p,pts in polys if len(pts)>=2]
def is_circle(pts):
    if len(pts)<12 or pts[0]!=pts[-1]: return False
    xs=[p[0] for p in pts]; ys=[p[1] for p in pts]
    return abs((max(xs)-min(xs))-(max(ys)-min(ys)))<=2
def convert(txt,barcode=0):
    polys=parse_hpgl(txt)
    arrows=[];cuts=[];marks=[]
    for pen,pts in polys:
        if pen==8:
            if not is_circle(pts): arrows.append(pts)
            else:
                xs=[p[0] for p in pts];ys=[p[1] for p in pts]
                marks.append(((min(xs)+max(xs))//2,(min(ys)+max(ys))//2))
        else: cuts.append(pts)
    allc=[p for pts in cuts for p in pts]
    minHx=min(p[0] for p in allc);maxHy=max(p[1] for p in allc)
    maxHx=max(p[0] for p in allc);minHy=min(p[1] for p in allc)
    if len(marks)>=2:
        mxmin=min(m[0] for m in marks);mxmax=max(m[0] for m in marks)
        mymin=min(m[1] for m in marks);mymax=max(m[1] for m in marks)
        bx=16+mymax; by=-mxmin
        W=(mymax-mymin)+33; H=(mxmax-mxmin)+1
    else:
        bx=MARGIN+maxHy; by=MARGIN-minHx
        W=(-minHy+bx)+MARGIN; H=(maxHx+by)+MARGIN
    def tr(p): return (-p[1]+bx, p[0]+by)
    def line(pts):
        t=[tr(p) for p in pts]
        return "M%d,%d K%s"%(t[0][0],t[0][1],",".join("%d,%d"%q for q in t[1:]))
    out="U0,0 I%d,%d GF0,0; GB%04d; GP; U0,0 D0,0,0,40 U "%(W,H,barcode)
    body=[line(a) for a in arrows for _ in range(3)]+[line(c) for c in cuts]
    return out+" ".join(body)+" U%d,0 @ VM0;"%W
if __name__=='__main__':
    print(convert(open(sys.argv[1]).read(),int(sys.argv[2]) if len(sys.argv)>2 else 0))
