"""Measure source colors/contours inside named regions. Emit editable native PPT groups.
The desktop path imports vector objects into PowerPoint through COM, never screen automation.
"""
import argparse
from copy import deepcopy
import csv
import json
import math
import os
from pathlib import Path
import tempfile
import zipfile

import contourpy
from lxml import etree as ET
import numpy as np
from PIL import Image, ImageOps, ImageColor
from scipy import ndimage as nd
from scipy.cluster.vq import kmeans2
from scipy.spatial import cKDTree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Pt
from tones import layered_fields, contours
from redraw import check, validate, transform, portable, rgb

def source(path, background=None):
    with Image.open(path) as raw:
        im = ImageOps.exif_transpose(raw)
        a = np.asarray(im.convert("RGBA")).astype(np.float32)
    if background is None:
        check(np.min(a[:,:,3])==255, "Transparency found. Set background explicitly for the preview.")
        n = max(1,min(a.shape[:2])//80)
        corners = np.stack([a[:n,:n,:3], a[-n:,:n,:3], a[:n,-n:,:3], a[-n:,-n:,:3]])
        background = tuple(np.rint(np.median(corners,axis=(0,1,2))).astype(int))
    else:
        background = ImageColor.getrgb(background)
    check(len(background)==3, "Use an opaque background")
    alpha = a[:,:,3:]/255
    return a[:,:,:3]*alpha + np.asarray(background,np.float32)*(1-alpha), tuple(map(int,background))


def region(layer, pic, bg):
    h,w = pic.shape[:2]
    y,x = np.ogrid[:h,:w]
    check(len(set(layer)&{'ellipse','polygon','box'}) <= 1, 'Choose one boundary')
    if 'ellipse' in layer:
        cx,cy,rx,ry,rot = layer['ellipse']
        t = math.radians(rot)
        u,v = x-cx,y-cy
        mask = ((u*math.cos(t)+v*math.sin(t))/rx)**2 + ((v*math.cos(t)-u*math.sin(t))/ry)**2 <= 1
    elif 'polygon' in layer:
        p = layer['polygon']
        mask = np.zeros((h,w),bool)
        for (a,b),(c,d) in zip(p,p[1:]+p[:1]):
            if b!=d:
                mask ^= ((b>y)!=(d>y)) & (x < (c-a)*(y-b)/(d-b)+a)
    else:
        a,b,c,d = layer.get('box',[0,0,w,h])
        mask = (x>=a)&(x<c)&(y>=b)&(y<d)
    loc = nd.find_objects(mask.astype('uint8'),max_label=1)[0]
    check(loc is not None, layer['name']+' is off canvas')
    r,g,b = pic[loc].transpose(2,0,1)
    keep = mask[loc].copy()
    for rule in layer.get('tests',[]):
        cr,cg,cb,minimum,maximum = rule
        v = cr*r + cg*g + cb*b
        keep &= (v>=minimum)&(v<=maximum)
    if layer.get("close",0):
        keep = nd.binary_closing(keep,iterations=layer['close'],border_value=0)
    if layer.get('holes'):
        keep = nd.binary_fill_holes(keep)
    if layer.get('grow',0):
        keep = nd.binary_dilation(keep,iterations=layer['grow'])
    if 'contrast' in layer:
        keep &= np.max(abs(pic[loc]-np.array(bg,dtype=np.float32)),axis=2)>layer['contrast']
    mask[loc] &= keep
    return mask


def reduce_ring(p,eps):
    # Iterative corner-preserving removal with a local error bound.
    p = p[:-1]
    for step in range(6):
        if len(p)<5:
            break
        prev = np.roll(p,1,0)
        d = np.roll(p,-1,0)-prev
        a = p-prev
        err = np.abs(d[:,0]*a[:,1]-d[:,1]*a[:,0]) / np.maximum(np.hypot(d[:,0],d[:,1]),1e-8)
        drop = err <= eps
        drop[1::2] &= ~drop[:-1:2][:len(drop[1::2])]
        drop[::2] &= ~np.roll(drop,1)[::2]
        if not drop.any() or (~drop).sum()<3:
            break
        p = p[~drop]
    return p


def paths(mask, minimum, eps):
    field = np.pad(mask.astype('float32'),1)
    if min(mask.shape)>2:
        field = nd.gaussian_filter(field,0.5)
    poly,offs = contourpy.contour_generator(z=field,fill_type='OuterOffset').filled(.48,1.5)
    for points,seq in zip(poly,offs):
        if len(points) < 4:
            continue
        a = points[seq[0]:seq[1]]
        if len(a)<5 or (len(a)<minimum*5+6 and abs(np.sum(a[:-1,0]*a[1:,1]-a[1:,0]*a[:-1,1]))<2*minimum):
            continue
        rings = [reduce_ring(points[i:j]-.5,eps) for i,j in zip(seq,seq[1:]) if j-i>=4]
        if rings:
            yield rings


def color_layers(pic, mask, claimed, params):
    # Estimate occluded substrate from nearest visible samples only on requested underlays.
    vis = mask & ~claimed
    check(vis.any(),params['name']+' is empty or completely covered. Fix its boundary or layer order.')
    domain = mask if params.get('underlay') else vis
    if params.get('bridge',0):
        # Cover only nearby missing patches beneath foreground groups.
        dist=nd.distance_transform_edt(~vis)
        domain=domain | (claimed & (dist < params['bridge']))
    sl = nd.find_objects(domain.astype('uint8'),max_label=1)[0]
    sel = vis[sl]
    colors = pic[sl][sel]
    sample = colors[::max(1,len(colors)//14000)]
    fine = params.get('quality','standard')=='fine'
    ncolor = params.get('colors',12)
    check(type(ncolor) is int and 1<=ncolor<=96,'Use 1..96 base colors')
    if fine:
        ncolor = max(1,min(96,round(ncolor*params.get('tone_scale',1.9))))
    k = min(ncolor,len(np.unique(sample.astype('uint8'),axis=0)))
    check(1 <= k <= 96,'Use 1..96 tones per component')
    pal = kmeans2(sample, k, iter=9, minit='++',seed=42)[0] if k>1 else sample.mean(0,keepdims=True)
    labels = np.full(sel.shape,-1,np.int16)
    labels[sel] = cKDTree(pal).query(colors)[1]
    if np.any(domain[sl] & ~sel):
        nearest = nd.distance_transform_edt(~sel,return_distances=False,return_indices=True)
        labels[domain[sl]] = labels[tuple(nearest)][domain[sl]]
        if params.get('texture_patch'):
            # Only for repetitive decorative textures. Never apply to data images.
            # Fill the invisible zone in patches from nearby visible parts of this component.
            missing = domain[sl] & ~sel
            d = nd.distance_transform_edt(sel)
            for radius in (18,9,4):
                safe = d > radius*1.45
                if not safe.any() or not missing.any():
                    continue
                safe[:radius,:]=False
                safe[-radius:,:]=False
                safe[:,:radius]=False
                safe[:,-radius:]=False
                if not safe.any():
                    continue
                coords = nd.distance_transform_edt(~safe,return_distances=False,return_indices=True)
                step=2*radius
                ys,xs=np.nonzero(missing)
                for grid in np.unique(np.column_stack([ys//step,xs//step]),axis=0):
                    y0,x0=grid*step
                    dest=missing[y0:y0+step,x0:x0+step]
                    y1,x1=coords[:,min(y0+radius,sel.shape[0]-1),min(x0+radius,sel.shape[1]-1)]
                    yy,xx=np.nonzero(dest)
                    if (y0+radius-y1)**2+(x0+radius-x1)**2 > (radius*16)**2:
                        continue
                    labels[y0+yy,x0+xx]=labels[y1-radius+yy,x1-radius+xx]
                    dest[:]=False
    origin = np.array([sl[1].start,sl[0].start])
    order = np.argsort(-np.bincount(labels[labels>=0],minlength=k))
    base=int(np.argmin(np.sum((pal-colors.mean(axis=0))**2,axis=1)))
    order=[base]+[j for j in order if j!=base]
    if fine:
        fields=layered_fields(labels,pal)
    else:
        fields=((j, labels>=0 if i==0 else labels==j,0,1) for i,j in enumerate(order))
    for j,field,level,levels in fields:
        col = tuple(map(int,np.rint(pal[j]).clip(0,255)))
        count, bundle = 0,[]
        area,eps=params.get('area',2.2),params.get('tolerance',.44)
        if fine:
            # Coarse shadows and highlights need their small contours preserved.
            minimum = min(.65,area) if level<levels-1 else area
            items=contours(field,minimum,eps*.68)
        else:
            items=paths(field,area,eps)
        for rings in items:
            n = sum(map(len,rings))
            if count and count+n>5500:
                yield col,bundle,(fine and level==levels-1)
                count,bundle = 0,[]
            bundle.extend(r+origin for r in rings)
            count += n
        if bundle:
            yield col,bundle,(fine and level==levels-1)


def add_path(slide,rings,color,name,scale,edge,compact=False,soft=0):
    # Multiple closed subpaths in one DrawingML shape preserve holes and local islands.
    points = np.vstack(rings)
    low = points.min(0)
    high = points.max(0)
    factor = scale*12700
    left,top = np.round(low*factor).astype(int)
    w,h = np.maximum(1,np.round((high-low)*factor).astype(int))
    shp = slide.shapes.add_shape(1,int(left),int(top),int(w),int(h))
    shp.name = name
    sp = shp._element.spPr
    # DrawingML maps local path units to the shape bounding box. A 1/16 source
    # pixel grid saves file size while keeping the physical dimensions in EMU.
    gw,gh=w,h
    if compact:
        factor=16
        gw,gh=np.maximum(1,np.rint((high-low)*factor).astype(int))
    path = []
    for ring in rings:
        verts = np.rint((ring-low)*factor).astype(int).tolist()
        if len(verts)<3:
            continue
        path.append('<a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>'%tuple(verts[0]))
        path.extend('<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo>'%(x,y) for x,y in verts[1:])
        path.append('<a:close/>')
    geo = '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="%d" h="%d">%s</a:path></a:pathLst></a:custGeom>'%(gw,gh,''.join(path))
    sp.replace(sp.prstGeom,ET.fromstring(geo))
    style = shp._element.find(qn('p:style'))
    if style is not None:
        shp._element.remove(style)
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor(*color)
    if soft>0:
        edge=soft
    if edge>0:
        shp.line.color.rgb = RGBColor(*color)
        shp.line.width = Pt(scale*edge)
        if soft>0:
            srgb=sp.xpath('./a:ln/a:solidFill/a:srgbClr')[0]
            ET.SubElement(srgb, qn('a:alpha'),val='31500')
        ET.SubElement(sp.get_or_add_ln(),qn('a:round'))
    else:
        shp.line.fill.background()
    return shp


def blank(deck,bg):
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(*bg)
    slide.shapes.turbo_add_enabled=True
    return slide


def grouped(slide, shapes, name):
    # Use the slide-local turbo counter. Avoid walking the entire drawing for each group.
    from pptx.oxml.shapes.groupshape import CT_GroupShape
    group = CT_GroupShape.new_grpSp(slide.shapes._next_shape_id,name)
    slide.shapes._spTree.insert_element_before(group,'p:extLst')
    for child in shapes:
        group.insert_element_before(child._element,'p:extLst')
    group.recalculate_extents()
    return slide.shapes._shape_factory(group)


def copy_to_grid(deck,items,bg,perpage):
    # Copy whole components with new, slide-local IDs, preserving editable subshapes.
    w,h = deck.slide_width,deck.slide_height
    cols = min(perpage,max(1,round(math.sqrt(perpage*w/h))))
    rows = max(1,perpage//cols)
    for i,obj in enumerate(items):
        ix=i%(cols*rows)
        if ix==0:
            slide = blank(deck,bg)
            serial = 2
        elem=deepcopy(obj._element)
        for a in elem.iter(qn('p:cNvPr')):
            a.set('id',str(serial))
            serial+=1
        slide.shapes._spTree.insert_element_before(elem,'p:extLst')
        clone=slide.shapes[-1]
        factor=min(.90*w/cols/max(1,obj.width),.84*h/rows/max(1,obj.height),4)
        clone.width,clone.height=round(obj.width*factor),round(obj.height*factor)
        clone.left=round((ix%cols+.5)*w/cols-clone.width/2)
        clone.top=round((ix//cols+.5)*h/rows-clone.height/2)
        yield [obj.name,len(obj.shapes) if hasattr(obj,'shapes') else 1,len(deck.slides)]


def desktop(temp, out, bg,w,h):
    from win32com.client import Dispatch
    app=Dispatch("PowerPoint.Application")
    app.Visible=-1
    work=app.Presentations.Open(str(temp),0,-1,-1)
    try:
        main=work.Slides.Item(1)
        main.FollowMasterBackground=0
        main.Background.Fill.Solid()
        main.Background.Fill.ForeColor.RGB=rgb('#%02x%02x%02x'%bg)
        work.SaveAs(str(out),24)
    finally:
        work.Saved=-1
        work.Close()
    checkdeck=app.Presentations.Open(str(out),-1,0,0)
    try:
        for i in range(1,checkdeck.Slides.Count+1):
            checkdeck.Slides.Item(i).Export(str(out.with_suffix(f'.{i}.png')),'PNG',w,h)
    finally:
        checkdeck.Close()


def audit(out,rows):
    with zipfile.ZipFile(out) as z:
        check(z.testzip() is None,'Damaged archive')
        check(not any(n.startswith('ppt/media/') for n in z.namelist()),'Unexpected media')
        for part in z.namelist():
            if not part.startswith('ppt/slides/slide') or not part.endswith('.xml'):
                continue
            doc=ET.fromstring(z.read(part))
            ids=[a.get('id') for a in doc.iter(qn('p:cNvPr'))]
            check(len(ids)==len(set(ids)), 'Duplicate IDs')
            check(not list(doc.iter(qn('p:pic'))) and not list(doc.iter(qn('a:blip'))),'Picture found')
    deck=Presentation(str(out))
    expected={n for n,_,_ in rows}
    check({s.name for s in deck.slides[0].shapes}==expected,'Assembly mismatch')
    for i,slide in enumerate(deck.slides,1):
        if i>1:
            check({s.name for s in slide.shapes}=={n for n,_,p in rows if p==i},'Parts page mismatch')


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('image',type=Path)
    p.add_argument('plan',type=Path)
    p.add_argument('output',type=Path)
    p.add_argument('--portable',action='store_true',help='Build native DrawingML without desktop PowerPoint')
    a=p.parse_args()
    out=a.output.absolute()
    check(out.suffix.lower()=='.pptx','Use a PPTX destination')
    if not a.portable and os.name!='nt':
        raise SystemExit('Windows PowerPoint required. For offline output choose --portable explicitly.')
    plan=json.loads(a.plan.read_text(encoding='utf-8-sig'))
    pic,bg=source(a.image,plan.get('background'))
    h,w=pic.shape[:2]
    scale=max(960/max(w,h),72/min(w,h))
    check(plan['canvas']==[w,h] and max(w,h)/min(w,h)<=56,'Check source dimensions')
    quality=plan.get('quality','standard')
    check(quality in ('standard','fine'), 'Choose standard or fine')
    layers=[{'quality':quality,**layer} for layer in plan['layers']]
    names=[ob['name'] for ob in layers]
    native=plan.get('objects',[])
    if native:
        validate({'canvas':[w,h],'objects':native})
        names.extend(o['name'] for o in native)
    check(len(names)>0 and len(names)==len(set(n.casefold() for n in names)),'Unique names required')
    check(all(n.strip() and n.strip()[0] not in '+-=@' for n in names),'Invalid name')
    index=out.with_suffix('.csv')
    targets=[out,index]+([] if a.portable else [out.with_suffix(f'.{i}.png') for i in range(1,len(names)+2)])
    check(not any(os.path.lexists(f) for f in targets),'Choose a new output name')
    out.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory() as folder:
        temp=Path(folder)/'shapes.pptx'
        deck=Presentation()
        deck.slide_width,deck.slide_height=Pt(w*scale),Pt(h*scale)
        assembly=blank(deck,bg)
        claimed=np.zeros((h,w),bool)
        masks=[]
        for ly in reversed(layers):
            check(set(ly)<=set('name quality tone_scale blend texture_patch bridge polygon ellipse box contrast tests grow holes close underlay tolerance area colors edge'.split()),'Unknown layer field')
            check(ly['quality'] in ('standard','fine') and .5<=ly.get('tone_scale',1.9)<=4, 'Invalid fidelity setting')
            check(0<=ly.get('blend',0)<=3,'Detail edge width must be between 0 and 3 pixels')
            m=region(ly,pic,bg)
            masks.append((ly,np.packbits(m),np.packbits(claimed)))
            claimed=claimed|m
        print('Canvas',w,h,'background',bg,'unassigned contrasting samples',int((~claimed & (np.max(abs(pic-np.asarray(bg)),axis=2)>32)).sum()),flush=True)
        objects=[]
        for ly,mask,cover in reversed(masks):
            mask=np.unpackbits(mask,count=w*h).reshape(h,w).view(bool)
            cover=np.unpackbits(cover,count=w*h).reshape(h,w).view(bool)
            parts=[]
            for j,(color,rings,detail) in enumerate(color_layers(pic,mask,cover,ly),1):
                parts.append(add_path(assembly,rings,color,ly['name']+f'-色阶{j:02}',scale,ly.get('edge',.48)*(.40 if ly['quality']=='fine' else 1),
                                      compact=ly['quality']=='fine',soft=ly.get('blend',0) if detail else 0))
            check(parts,ly['name']+' missing. Check region or lower area.')
            obj=grouped(assembly,parts,ly['name']) if len(parts)>1 else parts[0]
            obj.name=ly['name']
            objects.append(obj)
        if native:
            portable(temp,w*scale,h*scale,[('#%02x%02x%02x'%bg,[transform(o,scale) for o in native])])
            extra=Presentation(str(temp))
            for shape in extra.slides[0].shapes:
                elem=deepcopy(shape._element)
                elem.xpath('.//p:cNvPr')[0].set('id',str(assembly.shapes._next_shape_id))
                assembly.shapes._spTree.insert_element_before(elem,'p:extLst')
                objects.append(assembly.shapes[-1])
        # python-pptx may reuse a group ID in turbo mode. Renumber the whole slide.
        for pos,node in enumerate(assembly._element.iter(qn('p:cNvPr')),1):
            node.set('id',str(pos))
        count=plan.get('per_page',12)
        check(type(count)==int and 1<=count<=36,'per_page must be 1..36')
        rows=list(copy_to_grid(deck,objects,ImageColor.getrgb(plan['parts_bg']) if 'parts_bg' in plan else bg,count))
        deck.save(str(out if a.portable else temp))
        if not a.portable:
            desktop(temp,out,bg,w,h)
    audit(out,rows)
    with index.open('x',encoding='utf-8-sig',newline='') as f:
        writer=csv.writer(f)
        writer.writerow(['选择窗格名称','原生形状数','拆件页码'])
        writer.writerows(rows)
    print('DrawingML offline' if a.portable else 'Desktop PowerPoint COM',len(rows),'components',sum(r[1] for r in rows),'native shapes',len(deck.slides),'slides')

if __name__=='__main__':
    main()
