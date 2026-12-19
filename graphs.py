"""Conservative vector tracing for plotted, axis-bearing line art in a PDF."""
from __future__ import annotations
from dataclasses import dataclass
import math
import re
import fitz
import numpy as np

@dataclass(frozen=True)
class Trace:
    w: int
    h: int
    layers: list

def long_run(mask):
    padded=np.pad(mask,((0,0),(1,1)),constant_values=False)
    y0,x0=np.nonzero(~padded[:,:-1] & padded[:,1:])
    y1,x1=np.nonzero(padded[:,:-1] & ~padded[:,1:])
    if len(x0)==0 or not np.array_equal(y0,y1):
        return 0
    return int(np.max(x1-x0))

def direction(a,b):
    if b[0]>a[0]:return 0
    if b[1]>a[1]:return 1
    if b[0]<a[0]:return 2
    return 3

def polygons(mask):
    # Trace the oriented boundaries between ink and background. Right-turn
    # preference separates diagonally adjacent strokes; even-odd fill
    # preserves enclosed white areas of open points, digits, and letters.
    m=np.asarray(mask,dtype=bool)
    padded=np.pad(m,1,constant_values=False)
    edges={}
    for neighbour,shift in (
        (padded[:-2,1:-1],(0,0,1,0)),
        (padded[1:-1,2:],(1,0,1,1)),
        (padded[2:,1:-1],(1,1,0,1)),
        (padded[1:-1,:-2],(0,1,0,0)),
    ):
        ys,xs=np.where(m&~neighbour)
        a,b,c,d=shift
        for y,x in zip(ys.tolist(),xs.tolist()):
            edges.setdefault((x+a,y+b),[]).append((x+c,y+d))
    if sum(map(len,edges.values()))>170000:
        return None
    result=[]
    while edges:
        start=next(iter(edges))
        cur=start
        before=None
        poly=[]
        while True:
            nexts=edges.get(cur)
            if not nexts:
                return None
            if len(nexts)==1 or before is None:
                nxt=nexts[-1]
            else:
                heading=direction(before,cur)
                nxt=min(nexts,key=lambda k:{1:0,0:1,3:2,2:3}[(direction(cur,k)-heading)%4])
            nexts.remove(nxt)
            if not nexts:del edges[cur]
            if before is None or direction(before,cur)!=direction(cur,nxt):
                poly.append(cur)
            before,cur=cur,nxt
            if cur==start:break
        if len(poly)>2:
            arr=np.array(poly,dtype=np.float32)
            nxt=np.roll(arr,-1,axis=0)
            area=abs(float(np.sum(arr[:,0]*nxt[:,1]-nxt[:,0]*arr[:,1])))*.5
            if area>=1:
                result.append(simplify_polygon(arr))
    return result

def simplify_chain(p, tol=.65):
    # Iterative Ramer-Douglas-Peucker. At 120mm / ~1400 samples,
    # tolerance is about 0.16 PDF pt (well below a thin plotted axis).
    if len(p)<4:return p
    keep={0,len(p)-1}
    todo=[(0,len(p)-1)]
    while todo:
        lo,hi=todo.pop()
        if hi-lo<2:continue
        a,b=p[lo],p[hi]
        v=b-a; t=p[lo+1:hi]-a; den=float(v@v)
        if den==0:dist=np.linalg.norm(t,axis=1)
        else:
            f=np.clip((t@v)/den,0,1)
            dist=np.linalg.norm(t-f[:,None]*v,axis=1)
        u=int(np.argmax(dist))
        if dist[u]>tol:
            k=lo+1+u;keep.add(k);todo.extend(((lo,k),(k,hi)))
    return p[sorted(keep)]

def simplify_polygon(p):
    if len(p)<=8:return p.tolist()
    far=int(np.argmax(np.sum((p-p[0])**2,axis=1)))
    a=simplify_chain(p[:far+1])
    b=simplify_chain(np.concatenate((p[far:],p[:1])))
    out=np.concatenate((a[:-1],b[:-1]))
    return (out if len(out)>=3 else p).tolist()

def trace_xref(doc, xref, require_axes=True):
    try:
        pm=fitz.Pixmap(doc,xref)
        w,h=pm.width,pm.height
        if w<150 or h<90 or w*h>6_500_000 or pm.colorspace is None:
            return None
        if pm.colorspace.n not in (1,3):
            pm=fitz.Pixmap(fitz.csRGB,pm)
        a=np.frombuffer(pm.samples,dtype=np.uint8).reshape((h,w,pm.n))
        c=a[:,:,:pm.colorspace.n]
        strength=(255-c.min(axis=2)).astype(np.uint8)
        # A soft mask stores transparency outside the original image, used
        # e.g. by transparent chart PNGs.
        for ref in [doc.xref_get_key(xref,"SMask")]:
            if ref[0]=="xref":
                sm=fitz.Pixmap(doc,int(ref[1].split()[0]))
                if sm.width==w and sm.height==h and sm.n==1:
                    alpha=np.frombuffer(sm.samples,dtype=np.uint8).reshape(h,w)
                    strength=((strength.astype(np.uint16)*alpha+127)//255).astype(np.uint8)
        light=strength>=29
        fraction=float(light.mean())
        if not .001<=fraction<=.19:return None
        subw=max(1,int(.03*w));subh=max(1,int(.03*h))
        body=light[subh:h-subh,subw:w-subw]
        if require_axes and not (long_run(body)>=w*.20 and long_run(body.T)>=h*.16):
            return None
        strong=strength>=109
        if float(strong.mean())<.0005:return None
        if c.shape[2]==3:
            colors=c[strong].astype(np.int16)
            chroma=colors.max(1)-colors.min(1)
            # Do not silently flatten multicolour legends. Accept dark-neutral
            # or blue/violet single-ink diagrams with a white background.
            single=(chroma<32)|((colors[:,2]>=colors[:,0]-6)&(colors[:,2]>=colors[:,1]-9))
            if float(single.mean())<.97:return None
        found=[]
        for mask in (light,strong):
            poly=polygons(mask)
            if not poly or len(poly)>4000:return None
            found.append(poly)
        return Trace(w,h,found)
    except (RuntimeError,ValueError,TypeError):
        return None

def draw_trace(page, bbox, t, ink, sway):
    shape=page.new_shape()
    for order,layer in enumerate(t.layers):
        # Same continuous warp for both layers: open/closed marker topology
        # and the shape of the axes remain unchanged. Varies by < 0.34 pt.
        for p in layer:
            points=[]
            for u,v in p:
                x=bbox.x0+u/t.w*bbox.width
                y=bbox.y0+v/t.h*bbox.height
                dx=(.24*math.sin(y*.066+x*.019)+.06*math.sin(y*.15))*sway
                dy=(.23*math.sin(x*.051+y*.024)+.07*math.sin(x*.12))*sway
                points.append(fitz.Point(x+dx,y+dy))
            shape.draw_polyline(points+[points[0]])
        light=.40 if order==0 else .015
        color=tuple(c+(1-c)*light for c in ink)
        shape.finish(width=0,color=None,fill=color,even_odd=True,closePath=False)
    shape.commit()

def vectorize(doc, ink, amount=.75, require_axes=True):
    traced=0
    cache={}
    replaced=set()
    for page in doc:
        byref={}
        for i in page.get_image_info(xrefs=True):
            byref.setdefault(i["xref"],[]).append(i)
        direct=page.get_images(full=True)
        for ref,infos in byref.items():
            aliases=[record for record in direct if record[0]==ref]
            if ref==0 or len(aliases)!=1 or aliases[0][-1]!=0:
                continue
            if any(not (abs(z["transform"][1])<.001 and abs(z["transform"][2])<.001 and z["transform"][0]>0 and z["transform"][3]>0) for z in infos):
                continue
            name=aliases[0][7].encode("ascii")
            pat=rb"(?<!\S)/"+re.escape(name)+rb"\s+Do(?!\S)"
            streams=[]
            hits=0
            for xref in page.get_contents():
                before=doc.xref_stream(xref)
                after,count=re.subn(pat,b"",before)
                if count:
                    streams.append((xref,after));hits+=count
            if hits!=len(infos):
                continue
            if ref not in cache:
                cache[ref]=trace_xref(doc,ref,require_axes)
            t=cache[ref]
            if t is None:continue
            # Add the vectors before discarding the original drawing call.
            for info in infos:
                draw_trace(page,fitz.Rect(info["bbox"]),t,ink,amount)
            for xref,after in streams:
                doc.update_stream(xref,after)
            traced+=len(infos)
            replaced.add(ref)
    if replaced:
        still_used={i["xref"] for page in doc for i in page.get_image_info(xrefs=True)}
        for ref in replaced-still_used:
            # Writer can leave the old image in a shared resource dictionary.
            # Replace its now-unused payload too, so no original bitmap is
            # carried into the successful vector conversion.
            doc.update_object(ref,"<< /Type /XObject /Subtype /Form /BBox [0 0 0 0] >>")
            doc.update_stream(ref,b"")
    return traced
