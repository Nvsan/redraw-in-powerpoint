"""Adaptive native color layers. Retain contour holes and avoid tiling the image."""
import numpy as np
from scipy import ndimage as nd
from scipy.cluster.hierarchy import linkage, fcluster
import contourpy


def layered_fields(labels, palette):
    """Underpaint similar colors as a family, refine the visible islands on top."""
    k = len(palette)
    valid = labels >= 0
    mass = np.bincount(labels[valid], minlength=k)
    groups = [np.zeros(k, dtype=int)]
    if k >= 7:
        tree = linkage(palette, method="ward")
        groups.append(fcluster(tree, round(k**0.56), criterion='maxclust'))
    groups.append(np.arange(k))
    under = np.full(k, -1, int)
    for level, membership in enumerate(groups):
        for family in np.unique(membership):
            ids = np.flatnonzero((membership == family) & (mass > 0))
            if not len(ids):
                continue
            center = np.average(palette[ids], axis=0, weights=mass[ids])
            distance = np.linalg.norm(palette[ids]-center,axis=1)
            j = ids[np.argmin(distance)]
            if np.all(under[ids] == j):
                continue
            if level == 0:
                mask = valid
            elif len(ids) == 1:
                mask = labels == j
            else:
                mask = valid & (membership[labels] == family)
            under[ids] = j
            yield j, mask, level, len(groups)


def simplify(rings, size, epsilon):
    """Simplify rings in parallel. No segment can jump between disconnected contours."""
    points = rings
    for step in range(6):
        start = np.cumsum(size) - size
        idx = np.arange(len(points))
        pos = idx - np.repeat(start, size)
        # Keep index zero fixed, and never delete adjacent vertices.
        test = (pos % 2 == 1) & np.repeat(size >= 6, size)
        if not test.any():
            break
        ahead = idx + 1
        ahead[start+size-1] = start
        delta = points[ahead] - points[idx-1]
        rel = points - points[idx-1]
        cross = np.abs(rel[:,0]*delta[:,1]-rel[:,1]*delta[:,0])
        remove = test & (cross <= epsilon * np.hypot(delta[:,0],delta[:,1]))
        if not remove.any():
            break
        size = size - np.add.reduceat(remove.astype(int), start)
        points = points[~remove]
    return np.split(points,np.cumsum(size)[:-1])


def contours(mask, area, tolerance, smoothing=.46):
    """Extract and coalesce native contour subpaths with consistent winding."""
    a = np.pad(mask.astype('float32'),1)
    if smoothing:
        a=nd.gaussian_filter(a,smoothing)
    p, ro, po = contourpy.contour_generator(z=a,fill_type='ChunkCombinedOffsetOffset').filled(.48,1.5)
    if p[0] is None:
        return
    pts = p[0] - .5
    ro, po = ro[0].astype(int), po[0].astype(int)
    size = np.diff(ro) - 1
    seg = pts[:-1,0]*pts[1:,1]-pts[1:,0]*pts[:-1,1]
    seg[ro[1:-1]-1] = 0
    areas = np.abs(np.add.reduceat(seg,ro[:-1]))*.5
    outer = po[:-1]
    use = (areas[outer] >= area) & (size[outer] >= 3)
    if not use.any():
        return
    ring_ok = np.repeat(use,np.diff(po)) & (size>=3)
    keep=np.repeat(ring_ok, size+1)
    keep[ro[1:]-1] = False
    rings=simplify(pts[keep],size[ring_ok],tolerance)
    counts=np.add.reduceat(ring_ok.astype(int),outer)[use]
    base=0
    for n in counts:
        yield rings[base:base+n]
        base+=n
