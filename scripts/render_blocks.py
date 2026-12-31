import ezdxf, os, sys, math
import jgcommon as _J
D=os.path.join(_J.default_base(),"dxf_pod")
def segs_of(block, doc, depth=0):
    out=[]
    for e in block:
        t=e.dxftype()
        if t=="LINE":
            out.append(((e.dxf.start.x,e.dxf.start.y),(e.dxf.end.x,e.dxf.end.y)))
        elif t=="LWPOLYLINE":
            pts=[(p[0],p[1]) for p in e.get_points("xy")]
            for a,b in zip(pts,pts[1:]): out.append((a,b))
            if e.closed and len(pts)>2: out.append((pts[-1],pts[0]))
        elif t=="POLYLINE":
            try:
                pts=[(v.dxf.location.x,v.dxf.location.y) for v in e.vertices]
                for a,b in zip(pts,pts[1:]): out.append((a,b))
                if e.is_closed and len(pts)>2: out.append((pts[-1],pts[0]))
            except Exception: pass
        elif t=="CIRCLE":
            c=e.dxf.center; r=e.dxf.radius
            prev=None
            for i in range(25):
                a=2*math.pi*i/24; p=(c.x+r*math.cos(a), c.y+r*math.sin(a))
                if prev: out.append((prev,p))
                prev=p
        elif t=="ARC":
            c=e.dxf.center; r=e.dxf.radius
            a0=math.radians(e.dxf.start_angle); a1=math.radians(e.dxf.end_angle)
            prev=None
            for i in range(13):
                a=a0+(a1-a0)*i/12; p=(c.x+r*math.cos(a), c.y+r*math.sin(a))
                if prev: out.append((prev,p))
                prev=p
        elif t=="INSERT" and depth<2:
            try: out+=segs_of(doc.blocks[e.dxf.name], doc, depth+1)
            except Exception: pass
    return out
def ascii_art(segs, W=42, H=22):
    if not segs: return "(空)"
    xs=[p[0] for s in segs for p in s]; ys=[p[1] for s in segs for p in s]
    x0,x1,y0,y1=min(xs),max(xs),min(ys),max(ys)
    if x1-x0<1e-9: x1=x0+1
    if y1-y0<1e-9: y1=y0+1
    grid=[[" "]*W for _ in range(H)]
    for (ax,ay),(bx,by) in segs:
        n=max(2,int(max(abs(bx-ax),abs(by-ay))/max((x1-x0)/W,(y1-y0)/H)*1.5)+2)
        for i in range(n+1):
            x=ax+(bx-ax)*i/n; y=ay+(by-ay)*i/n
            cx=int(round((x-x0)/(x1-x0)*(W-1))); cy=int(round((y1-y)/(y1-y0)*(H-1)))
            if 0<=cy<H and 0<=cx<W: grid[cy][cx]="#"
    return "\n".join("".join(r) for r in grid)
if __name__=="__main__":
    fn=sys.argv[1]; names=sys.argv[2:]
    doc=ezdxf.readfile(os.path.join(D,fn))
    for bn in names:
        if bn not in doc.blocks: print("NO",bn); continue
        b=doc.blocks[bn]
        segs=segs_of(b,doc)
        cnt={}
        for e in b: cnt[e.dxftype()]=cnt.get(e.dxftype(),0)+1
        print(f"===== {bn}  ents={cnt}")
        print(ascii_art(segs))
