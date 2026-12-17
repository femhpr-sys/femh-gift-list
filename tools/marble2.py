r"""產生大理石紋理 SVG（白底＋粉色細紋路網），輸出到 preview\marble.svg 供調整，也提供 data URI 給 Index.html"""
import sys, math
from urllib.parse import quote
def table(w, n=48):
    return ' '.join('%.3f' % math.exp(-((k / (n - 1) - 0.5) / w) ** 2) for k in range(n))
def vein(fid, freq, octv, seed, w, rgb, blur=0.45):
    r, g, bl = rgb
    return (f"<filter id='{fid}' x='0' y='0' width='100%' height='100%' color-interpolation-filters='sRGB'>"
            f"<feTurbulence type='fractalNoise' baseFrequency='{freq}' numOctaves='{octv}' seed='{seed}'/>"
            f"<feColorMatrix type='matrix' values='0 0 0 0 {r}  0 0 0 0 {g}  0 0 0 0 {bl}  1 0 0 0 0'/>"
            f"<feComponentTransfer><feFuncA type='table' tableValues='{table(w)}'/></feComponentTransfer>"
            f"<feGaussianBlur stdDeviation='{blur}'/></filter>")
def svg_text(seed=4):
    return ("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 1400 520' preserveAspectRatio='xMidYMid slice'><defs>"
        "<filter id='cl' x='0' y='0' width='100%' height='100%' color-interpolation-filters='sRGB'>"
        f"<feTurbulence type='fractalNoise' baseFrequency='0.0028 0.004' numOctaves='3' seed='{seed+2}'/>"
        "<feColorMatrix type='matrix' values='0 0 0 0 0.99  0 0 0 0 0.90  0 0 0 0 0.76  0 0 1.5 0 -0.58'/></filter>"
        + vein('v1', '0.0038 0.0055', 4, seed, 0.0034, (0.72, 0.45, 0.60))
        + vein('v1g', '0.0038 0.0055', 4, seed, 0.011, (0.86, 0.66, 0.78), 2.6)
        + vein('v2', '0.0085 0.012', 4, seed + 5, 0.0032, (0.78, 0.56, 0.60))
        + vein('v3', '0.018 0.024', 3, seed + 11, 0.0028, (0.84, 0.66, 0.69))
        + "</defs><rect width='1400' height='520' fill='#ffffff'/>"
        "<rect width='1400' height='520' filter='url(#cl)' opacity='.16'/>"
        "<rect width='1400' height='520' filter='url(#v1g)' opacity='.16'/>"
        "<rect width='1400' height='520' filter='url(#v3)' opacity='.38'/>"
        "<rect width='1400' height='520' filter='url(#v2)' opacity='.5'/>"
        "<rect width='1400' height='520' filter='url(#v1)' opacity='.62'/></svg>")
def data_uri(seed=4):
    s = svg_text(seed).replace('\n', '')
    return 'data:image/svg+xml,' + quote(s, safe="/:=' ,.-()")
if __name__ == '__main__':
    seed = int(sys.argv[1]) if len(sys.argv) > 1 else 4
    open('preview/marble.svg', 'w', encoding='utf-8').write(svg_text(seed))
    open('preview/marble_test.html', 'w', encoding='utf-8').write("<body style='margin:0;background:#fff'><img src='marble.svg' style='width:1400px;height:520px;display:block'></body>")
    print('ok')
