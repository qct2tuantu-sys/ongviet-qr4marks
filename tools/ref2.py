import math,sys
sys.path.insert(0,'/tmp/an'); import ref
def parse_raw(path):
    P=[];pen=1;cur=None
    for c in open(path).read().replace('\r','').replace('\n','').split(';'):
        c=c.strip();op=c[:2].upper();rest=c[2:].strip()
        if op=='SP': pen=int(float(rest)); cur=None
        elif op in('PU','PD'):
            v=[int(float(t)) for t in rest.replace(',',' ').split() if t]
            if op=='PU': cur=[pen,[(v[-2],v[-1])]];P.append(cur)
            elif cur is not None:
                for k in range(0,len(v)-1,2): cur[1].append((v[k],v[k+1]))
    return [(p,pts) for p,pts in P if len(pts)>1]
def bb(pts):
    xs=[x for x,y in pts];ys=[y for x,y in pts];return min(xs),max(xs),min(ys),max(ys)
def classify(P):
    circ=[];rect=[];arrow=[];other=[]
    for i,(pen,pts) in enumerate(P):
        x0,x1,y0,y1=bb(pts)
        if len(pts)>=12 and pts[0]==pts[-1] and abs((x1-x0)-(y1-y0))<=2: circ.append(i)
        elif pen==8: arrow.append(i)
        elif len(pts)==5 and pts[0]==pts[-1] and len({x for x,y in pts})==2 and len({y for x,y in pts})==2: rect.append(i)
        else: other.append(i)
    return circ,rect,arrow,other
if __name__=='__main__':
    P=parse_raw('/mnt/user-data/uploads/60aa3d4e-file_tho.plt')
    circ,rect,arrow,other=classify(P)
    print(len(P),len(circ),len(rect),len(arrow),len(other))
    for i in circ: x0,x1,y0,y1=bb(P[i][1]);print('circ',P[i][0],(x0+x1)//2,(y0+y1)//2,x1-x0)
    for i in rect: print('rect',P[i][0],bb(P[i][1]))
    for i in arrow: print('arrow',bb(P[i][1]))
    ob=[bb(P[i][1]) for i in other]; print(len(ob)); 
    outside=[i for i in other if bb(P[i][1])[1]<75367]; print('outside frame others',len(outside))
