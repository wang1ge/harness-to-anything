import json, math, pathlib

root = pathlib.Path(__file__).resolve().parents[1]
hta = json.loads((root / 'artifacts/eval/latest.json').read_text(encoding='utf-8-sig'))
uia = json.loads((root / 'examples/eval/results/uia-baseline.json').read_text(encoding='utf-8-sig'))
vis = json.loads((root / 'examples/eval/results/vision-runs.json').read_text(encoding='utf-8-sig'))

rows = hta['rows']
hta_tokens = hta['totalTokens']
hta_ms = hta['totalMs']
hta_pass = hta['passed']
n_hta = hta['total']

uia_tokens = sum(x['tokens'] for x in uia)
uia_ok = sum(1 for x in uia if x['ok'])
n_uia = len(uia)

v = vis['runs']
v_tokens = sum(x['totalTokens'] for x in v)
v_ok = sum(1 for x in v if x['outcome'] == 'success')
n_v = len(v)

arms = [
    ('HTA object ops', hta_tokens / n_hta, hta_pass / n_hta, hta_tokens, n_hta),
    ('bare UIA tree', uia_tokens / n_uia, uia_ok / n_uia, uia_tokens, n_uia),
    ('screenshots only', v_tokens / n_v, v_ok / n_v, v_tokens, n_v),
]

print('HTA', n_hta, 'pass', hta_pass, 'tokens', hta_tokens, 'ms', hta_ms)
print('UIA', n_uia, 'ok', uia_ok, 'tokens', uia_tokens)
print('VIS', n_v, 'ok', v_ok, 'tokens', v_tokens)
for a in arms:
    print(f'{a[0]:20s} avg={a[1]:9.1f} rate={a[2]*100:5.1f}% total={a[3]:7d} n={a[4]}')

groups = {}
for r in rows:
    g = groups.setdefault(r['group'], [0, 0, 0])
    g[0] += 1
    g[1] += r['tokens']
    g[2] += 1 if r['ok'] else 0
for g, (n, tok, ok) in sorted(groups.items()):
    print(f'group {g:14s} n={n:2d} ok={ok:2d} tokens={tok:6d} avg={tok/n:7.1f}')

W, H = 760, 420
left, right, top, bottom = 80, 40, 46, 60
pw, ph = W - left - right, H - top - bottom
xmin, xmax = math.log10(200), math.log10(20000)

def sx(tok):
    return left + (math.log10(tok) - xmin) / (xmax - xmin) * pw

def sy(rate):
    return top + (1 - rate) * ph

p = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}" font-family="Segoe UI, Noto Sans SC, sans-serif">',
     f'<rect width="{W}" height="{H}" fill="#ffffff"/>',
     f'<text x="{left}" y="26" font-size="15" font-weight="600" fill="#111">Cost vs success rate: three baselines (2026-12-15)</text>',
     f'<text x="{left}" y="42" font-size="11" fill="#555">x = average tokens per attempted task (log scale); y = success rate; task sets differ per arm</text>']

for g in (200, 500, 1000, 2000, 5000, 10000, 20000):
    x = sx(g)
    p.append(f'<line x1="{x:.1f}" y1="{top}" x2="{x:.1f}" y2="{top+ph}" stroke="#eeeeee"/>')
    p.append(f'<text x="{x:.1f}" y="{top+ph+16}" font-size="10" fill="#777" text-anchor="middle">{g}</text>')
for pct in (0, 25, 50, 75, 100):
    y = sy(pct / 100)
    p.append(f'<line x1="{left}" y1="{y:.1f}" x2="{left+pw}" y2="{y:.1f}" stroke="#eeeeee"/>')
    p.append(f'<text x="{left-8}" y="{y+4:.1f}" font-size="10" fill="#777" text-anchor="end">{pct}%</text>')

p.append(f'<line x1="{left}" y1="{top+ph}" x2="{left+pw}" y2="{top+ph}" stroke="#999"/>')
p.append(f'<line x1="{left}" y1="{top}" x2="{left}" y2="{top+ph}" stroke="#999"/>')
p.append(f'<text x="{left+pw/2:.1f}" y="{H-12}" font-size="11" fill="#555" text-anchor="middle">avg tokens / task</text>')
p.append(f'<text x="16" y="{top+ph/2:.1f}" font-size="11" fill="#555" transform="rotate(-90 16 {top+ph/2:.1f})" text-anchor="middle">success rate</text>')

colors = ['#1f6feb', '#b45309', '#0f766e']
for i, (name, avg, rate, total, n) in enumerate(arms):
    x, y = sx(avg), sy(rate)
    p.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="7" fill="{colors[i]}" opacity="0.9"/>')
    anchor, dx = ('end', -12) if i == 1 else ('start', 12)
    p.append(f'<text x="{x+dx:.1f}" y="{y-12:.1f}" font-size="11" font-weight="600" fill="{colors[i]}" text-anchor="{anchor}">{name}</text>')
    p.append(f'<text x="{x+dx:.1f}" y="{y+5:.1f}" font-size="10" fill="#444" text-anchor="{anchor}">{avg:.0f} tok/task · {rate*100:.0f}% · n={n}</text>')

p.append('</svg>')
(root / 'docs/eval-cost-success.svg').write_text('\n'.join(p), encoding='utf-8')
print('svg written')
