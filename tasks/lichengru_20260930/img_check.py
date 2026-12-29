# -*- coding: utf-8 -*-
"""Inspect image5 (frontend module fig) for screenshot artifacts: selection handles,
non-white background, border pixels. Compare with image15 (ER diagram)."""
import sys
from PIL import Image

for name in ('image5.png', 'image13.png', 'image15.png', 'image6.png', 'image11.png'):
    p = '_task/lichengru/thesis_media/' + name
    im = Image.open(p).convert('RGB')
    w, h = im.size
    px = im.load()
    # count pure-white and near-white
    from collections import Counter
    c = Counter()
    nonwhite = 0
    for y in range(h):
        for x in range(w):
            r, g, b = px[x, y]
            c[(r, g, b)] += 1
    tot = w * h
    top = c.most_common(6)
    # border pixels
    print('--- %s %dx%d' % (name, w, h))
    for col, n in top:
        print('    %-16s %8d  %.2f%%' % (str(col), n, 100.0 * n / tot))
    # edges: is there a frame?
    corners = [px[0, 0], px[w-1, 0], px[0, h-1], px[w-1, h-1]]
    print('    corners:', corners)
    edge = [px[x, 0] for x in (0, w//4, w//2, 3*w//4, w-1)]
    print('    top edge:', edge)
