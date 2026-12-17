#target photoshop
/*
  PSDEE case 2931: burning fireball (v14)
  岩壳火球：炽热熔岩底 + 几处热点的放射状裂隙 + 暗色岩壳碎块 + 球后火舌 + 火星。
  "__OUT__" is replaced by scripts\run-ps-case.ps1 with an absolute PSD path.
*/
app.bringToFront();
var oldUnits = app.preferences.rulerUnits;
app.preferences.rulerUnits = Units.PIXELS;
var oldDialogs = app.displayDialogs;
app.displayDialogs = DialogModes.NO;
var fillErrors = 0, lastFillError = "";

// cleanup leftover case docs from previous runs
for (var dd = app.documents.length - 1; dd >= 0; dd--) {
    var d0 = app.documents[dd];
    if (d0.name.indexOf("case-") === 0) {
        try { d0.close(SaveOptions.DONOTSAVECHANGES); } catch (eClose) { }
    }
}

var W = 800, H = 800;
var doc = app.documents.add(W, H, 72, "case-fireball", NewDocumentMode.RGB, DocumentFill.WHITE);
var cx = 400, cy = 500;
var R = 158;

function C(r, g, b) {
    var c = new SolidColor();
    c.rgb.red = Math.max(0, Math.min(255, Math.round(r)));
    c.rgb.green = Math.max(0, Math.min(255, Math.round(g)));
    c.rgb.blue = Math.max(0, Math.min(255, Math.round(b)));
    return c;
}
function lerp(a, b, t) { return a + (b - a) * t; }
function rnd(a, b) { return a + Math.random() * (b - a); }
function newLayer(name, blend, opacity) {
    var l = doc.artLayers.add();
    l.name = name;
    if (blend) l.blendMode = blend;
    l.opacity = (opacity === undefined ? 100 : opacity);
    return l;
}
function circlePts(ccx, ccy, r, n) {
    var pts = [];
    var cnt = n || 56;
    for (var a = 0; a < cnt; a++) {
        var th = a * Math.PI * 2 / cnt;
        pts.push([ccx + Math.cos(th) * r, ccy + Math.sin(th) * r]);
    }
    return pts;
}
function circle(ccx, ccy, r) { doc.selection.select(circlePts(ccx, ccy, r)); }
function rect(x0, y0, x1, y1) { doc.selection.select([[x0, y0], [x1, y0], [x1, y1], [x0, y1]]); }
function fill(col) {
    var b = null;
    try { b = doc.selection.bounds; } catch (e) { b = null; }
    var w = (b === null) ? 0 : b[2] - b[0];
    var h = (b === null) ? 0 : b[3] - b[1];
    var onCanvas = (b !== null) && b[2] > 0 && b[3] > 0 && b[0] < W && b[1] < H;
    if (w >= 0.5 && h >= 0.5 && onCanvas) {
        try { doc.selection.fill(col); } catch (e) { fillErrors++; lastFillError = "fill:" + e.message; }
    }
    doc.selection.deselect();
}
function fillPts(pts, col) {
    doc.selection.select(pts);
    var b = null;
    try { b = doc.selection.bounds; } catch (e) { b = null; }
    if (b !== null && (b[2] - b[0]) >= 0.2 && (b[3] - b[1]) >= 0.2) {
        try { doc.selection.fill(col); } catch (e) { fillErrors++; lastFillError = "pts:" + e.message; }
    }
    doc.selection.deselect();
}
function disc(ccx, ccy, r, colorFn, step, feather) {
    for (var rr = r; rr >= step; rr -= step) {
        circle(ccx, ccy, rr);
        if (feather) doc.selection.feather(feather);
        fill(colorFn(rr / r));
    }
}
function clampToBall(px, py, factor) {
    var dx = px - cx, dy = py - cy;
    var dist = Math.sqrt(dx * dx + dy * dy);
    var lim = R * (factor === undefined ? 0.97 : factor);
    if (dist > lim && dist > 0) {
        return [cx + dx / dist * lim, cy + dy / dist * lim];
    }
    return [px, py];
}
// 从热点向外的一条裂隙（粗、短、带轻微分叉）
function fissure(sx, sy, ang, len, thick, depth) {
    var steps = 7;
    var seg = len / steps;
    var px = sx, py = sy, d = ang;
    var trail = [[px, py]];
    for (var s = 1; s <= steps; s++) {
        d += rnd(-0.16, 0.16);
        px += Math.cos(d) * seg;
        py += Math.sin(d) * seg;
        var p = clampToBall(px, py);
        px = p[0]; py = p[1];
        trail.push([px, py]);
        if (depth === 0 && s === 3 && Math.random() < 0.55) {
            fissure(px, py, d + (Math.random() < 0.5 ? -1 : 1) * rnd(0.55, 1.1), len * rnd(0.35, 0.55), thick * 0.7, depth + 1);
        }
    }
    var pts = [];
    for (var a = 0; a < trail.length; a++) {
        var t = a / (trail.length - 1);
        var w = thick * (1 - 0.45 * t);
        pts.push([trail[a][0], trail[a][1] - w]);
    }
    for (var b2 = trail.length - 1; b2 >= 0; b2--) {
        var t2 = b2 / (trail.length - 1);
        var w2 = thick * (1 - 0.45 * t2);
        pts.push([trail[b2][0], trail[b2][1] + w2]);
    }
    fillPts(pts, C(255, rnd(170, 230), rnd(70, 130)));
}
function flame(x, y, h, w, lean, col, blurv, wob) {
    var n = 9;
    var pts = [];
    for (var i = 0; i <= n; i++) {
        var t = i / n;
        var taper = 1 - 0.95 * Math.pow(t, 0.62);
        var off = lean * h * Math.pow(t, 1.8) + (wob === undefined ? 0 : wob) * Math.sin(t * 4.6) * w;
        pts.push([x - w * taper + off, y - h * t]);
    }
    pts.push([x + lean * h + rnd(-2.5, 2.5), y - h * 1.02]);
    for (var j = n; j >= 0; j--) {
        var t2 = j / n;
        var taper2 = 1 - 0.95 * Math.pow(t2, 0.62);
        var off2 = lean * h * Math.pow(t2, 1.8) + (wob === undefined ? 0 : wob) * Math.sin(t2 * 4.6) * w;
        pts.push([x + w * taper2 + off2, y - h * t2]);
    }
    fillPts(pts, col);
    if (blurv > 0) doc.activeLayer.applyGaussianBlur(blurv);
}

// ---------- 1. 背景 ----------
var bg = newLayer("bg", BlendMode.NORMAL, 100);
rect(0, 0, W, H);
fill(C(4, 2, 2));
disc(cx, cy - 30, 500, function (t) {
    var p = Math.pow(t, 2.6);
    return C(lerp(18, 4, p), lerp(5, 2, p), lerp(2, 2, p));
}, 24, 0);
bg.applyGaussianBlur(14);

// ---------- 2. 球后火焰 ----------
function flameCluster(cx0, baseY, count, hMin, hMax, wMin, wMax, leanRange) {
    var i;
    var mid = newLayer("fire-mid", BlendMode.LINEARDODGE, 55);
    for (i = 0; i < count; i++) {
        flame(cx0 + rnd(-80, 80), baseY + rnd(-14, 14), rnd(hMin, hMax), rnd(wMin, wMax),
            rnd(-leanRange, leanRange), C(255, rnd(44, 70), rnd(2, 9)), rnd(6.5, 11), rnd(-0.18, 0.18));
    }
    var hot = newLayer("fire-hot", BlendMode.LINEARDODGE, 64);
    for (i = 0; i < Math.round(count * 0.6); i++) {
        flame(cx0 + rnd(-56, 56), baseY + rnd(4, 22), rnd(hMin, hMax) * 0.52, rnd(wMin, wMax) * 0.4,
            rnd(-leanRange, leanRange), C(255, rnd(150, 205), rnd(60, 120)), rnd(2.4, 4.2), rnd(-0.1, 0.1));
    }
}
flameCluster(268, cy - R * 0.55, 7, 150, 300, 30, 54, 0.14);
flameCluster(400, cy - R * 0.72, 9, 190, 360, 32, 58, 0.1);
flameCluster(540, cy - R * 0.5, 7, 140, 280, 28, 50, 0.16);

// ---------- 3. 熔岩球 ----------
var ball = newLayer("ball", BlendMode.NORMAL, 100);
circle(cx, cy, R);
fill(C(14, 4, 2));
disc(cx + 10, cy + 22, R - 4, function (t) {
    var p = Math.pow(t, 0.95);
    return C(lerp(178, 24, p), lerp(72, 8, p), lerp(20, 4, p));
}, 6, 7);
ball.applyGaussianBlur(2.4);

// 顶部受火光
var topLight = newLayer("ball-toplight", BlendMode.SCREEN, 22);
circle(cx - 10, cy - R * 0.55, R * 0.7);
doc.selection.feather(85);
fill(C(255, 88, 18));
topLight.applyGaussianBlur(32);

// 底部压暗
var outline = newLayer("ball-outline", BlendMode.NORMAL, 72);
circle(cx, cy, R + 2);
doc.selection.select(circlePts(cx, cy, R - 9), SelectionType.DIMINISH);
doc.selection.feather(5);
fill(C(11, 4, 2));
outline.applyGaussianBlur(4);
var shade = newLayer("ball-shade", BlendMode.MULTIPLY, 70);
circle(cx + 4, cy + R * 0.95, R * 1.02);
doc.selection.feather(90);
fill(C(22, 7, 4));
shade.applyGaussianBlur(18);

// 暗色岩壳碎块，打破平滑
var plates = newLayer("crust-plates", BlendMode.MULTIPLY, 62);
for (var p = 0; p < 26; p++) {
    var ang0 = rnd(0, Math.PI * 2);
    var rad0 = R * rnd(0.15, 0.92);
    var pp = [cx + Math.cos(ang0) * rad0, cy + Math.sin(ang0) * rad0];
    var sz = rnd(9, 26);
    var pts = [];
    var verts = 5 + Math.floor(rnd(0, 3));
    for (var v = 0; v < verts; v++) {
        var an = v * Math.PI * 2 / verts + rnd(-0.4, 0.4);
        var rr = sz * rnd(0.55, 1.0);
        var q = clampToBall(pp[0] + Math.cos(an) * rr, pp[1] + Math.sin(an) * rr, 0.95);
        pts.push(q);
    }
    fillPts(pts, C(lerp(18, 34, Math.random()), lerp(6, 12, Math.random()), lerp(3, 6, Math.random())));
}
plates.applyGaussianBlur(1.8);

// 热点 + 放射状裂隙
var hotSpots = [[-0.35, 0.15], [0.3, -0.2], [0.05, 0.5], [-0.55, -0.45], [0.55, 0.35]];
var cracks = newLayer("fissures", BlendMode.LINEARDODGE, 95);
for (var h = 0; h < hotSpots.length; h++) {
    var hx = cx + hotSpots[h][0] * R;
    var hy = cy + hotSpots[h][1] * R;
    var nCrack = 3 + Math.floor(rnd(0, 2));
    for (var c = 0; c < nCrack; c++) {
        var ang = (c / nCrack) * Math.PI * 2 + rnd(-0.5, 0.5);
        fissure(hx, hy, ang, rnd(55, 105), rnd(1.3, 2.4), 0);
    }
    // 热点本身
    circle(hx, hy, rnd(5, 10));
    doc.selection.feather(6);
    fill(C(255, rnd(190, 240), rnd(110, 170)));
}
cracks.applyGaussianBlur(0.6);

var crackGlow = newLayer("fissure-glow", BlendMode.SCREEN, 40);
for (var h2 = 0; h2 < hotSpots.length; h2++) {
    circle(cx + hotSpots[h2][0] * R, cy + hotSpots[h2][1] * R, rnd(22, 40));
    doc.selection.feather(22);
    fill(C(255, 96, 20));
}
crackGlow.applyGaussianBlur(12);

// 轮廓
var rim = newLayer("ball-rim", BlendMode.LINEARDODGE, 30);
var rimPts = [];
for (var ra = 0; ra < 40; ra++) {
    var th = Math.PI * 1.0 + Math.PI * 1.0 * (ra / 39);
    rimPts.push([cx + Math.cos(th) * (R + 2), cy + Math.sin(th) * (R + 2)]);
}
for (var rb = 39; rb >= 0; rb--) {
    var th2 = Math.PI * 1.0 + Math.PI * 1.0 * (rb / 39);
    rimPts.push([cx + Math.cos(th2) * (R - 14), cy + Math.sin(th2) * (R - 14)]);
}
fillPts(rimPts, C(255, 96, 18));
rim.applyGaussianBlur(8);

var edge = newLayer("ball-edge", BlendMode.MULTIPLY, 82);
circle(cx, cy, R + 2);
doc.selection.select(circlePts(cx, cy, R - 26), SelectionType.DIMINISH);
doc.selection.feather(14);
fill(C(20, 6, 3));
edge.applyGaussianBlur(8);

// 火星颗粒
var grit = newLayer("grit", BlendMode.OVERLAY, 12);
circle(cx, cy, R - 5);
fill(C(128, 128, 128));
grit.applyAddNoise(22, NoiseDistribution.GAUSSIAN, true);
grit.applyGaussianBlur(0.6);

// ---------- 4. 前景压边的小火 ----------
var front = newLayer("fire-front", BlendMode.SCREEN, 38);
for (var f = 0; f < 8; f++) {
    var fx = cx + rnd(-160, 160);
    flame(fx, cy + R * 0.66, rnd(35, 80), rnd(10, 22), rnd(-0.2, 0.2),
        C(255, rnd(100, 160), rnd(30, 80)), rnd(2, 4), rnd(-0.15, 0.15));
}
front.applyGaussianBlur(2.4);

// ---------- 5. 火星 ----------
var sparks = newLayer("sparks", BlendMode.LINEARDODGE, 90);
for (var s4 = 0; s4 < 110; s4++) {
    var sx2 = Math.max(6, Math.min(W - 6, cx + rnd(-330, 330)));
    var sy2 = Math.max(6, Math.min(H - 6, cy - 70 - Math.random() * 390));
    circle(sx2, sy2, rnd(0.9, 2.8));
    fill(C(255, rnd(160, 236), rnd(70, 140)));
}
sparks.applyGaussianBlur(0.8);

app.refresh();
doc.saveAs(new File("__OUT__"), new PhotoshopSaveOptions(), false, Extension.LOWERCASE);
app.preferences.rulerUnits = oldUnits;
app.displayDialogs = oldDialogs;
"fireball:" + doc.width.as("px") + "x" + doc.height.as("px") + " layers=" + doc.layers.length + " fillErrors=" + fillErrors + (lastFillError ? " last=" + lastFillError : "");
