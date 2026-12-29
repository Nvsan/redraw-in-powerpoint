"""Measure source-space color error and local contrast on matched slide exports."""
import argparse
import numpy as np
from scipy.ndimage import gaussian_filter, map_coordinates
from trace import source


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("image")
    ap.add_argument("render")
    ap.add_argument("--previous", help="Optional earlier export of the same slide with the same crop")
    ap.add_argument("--background",help="Explicit RGB matte for an input with transparency")
    ap.add_argument("--rect",help="Slide boundary within render, excluding right and bottom")
    ap.add_argument("--roi",action="append",default=[],help="Source region x0,y0,x1,y1. Repeat for key details.")
    ap.add_argument("--foreground",type=int,help="Exclude samples within this maximum channel difference of a uniform background.")
    args=ap.parse_args()
    a,bg=source(args.image,args.background)
    h,w=a.shape[:2]

    def aligned(name):
        b,_=source(name,args.background)
        if args.rect:
            x,y,u,v=map(int,args.rect.split(','))
            if not (0<=x<u<=b.shape[1] and 0<=y<v<=b.shape[0]):
                ap.error('Invalid slide rectangle')
            b=b[y:v,x:u]
        if abs((b.shape[1]/b.shape[0])/(w/h)-1)>.01:
            ap.error("Aspect ratios differ by over 1%. Check slide and crop.")
        if b.shape==a.shape:
            return b
        yy,xx=np.indices((h,w),dtype=float)
        coords=[(yy+.5)*b.shape[0]/h-.5,(xx+.5)*b.shape[1]/w-.5]
        return np.stack([map_coordinates(b[:,:,i],coords,order=1,mode='nearest') for i in range(3)],axis=2)

    old = aligned(args.previous) if args.previous else None
    new = aligned(args.render)
    print('Reference size',w,h,'matte/corner estimate',bg)
    print('MAE is mean absolute RGB channel error, 0..255. Detail is grayscale deviation from Gaussian blur (sigma=2 source pixels).')
    def detail(x):
        g=x.mean(2)
        return np.mean(np.abs(g-gaussian_filter(g,2)))

    def report(title,selector,spatial=True):
        ref=a[selector]
        if not ref.size:
            ap.error('Empty evaluation area')
        displays=[new] if old is None else [old,new]
        errors=[np.abs(im[selector]-ref).mean() for im in displays]
        line=title+' MAE '+' -> '.join(f'{e:.3f}' for e in errors)
        if len(errors)>1 and errors[0]>0:
            line+=f' (change {100*(errors[1]/errors[0]-1):+.1f}%)'
        if spatial:
            line+=', detail '+' -> '.join([f'{detail(ref):.2f}']+[f'{detail(im[selector]):.2f}' for im in displays])
        print(line)

    report('Entire slide',np.s_[:,:])
    if args.foreground is not None:
        if not 0<=args.foreground<255:
            ap.error('Foreground threshold must be within 0..254')
        mask=np.max(abs(a-np.asarray(bg,dtype=np.float32)),axis=2)>args.foreground
        report(f'Foreground ({mask.sum()} pixels)',mask,False)
    for roi in args.roi:
        x,y,u,v=map(int,roi.split(','))
        if not (0<=x<u<=w and 0<=y<v<=h):
            ap.error('Invalid source ROI')
        report(roi,np.s_[y:v,x:u])

if __name__ == '__main__':
    main()
