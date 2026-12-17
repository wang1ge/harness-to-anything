#target photoshop
/*
  PSDEE case: neon sign poster (v1)
  暗墙背景 + 多层霓虹字（青/品红）+ 灯管圆环 + 光雾，模拟夜间霓虹灯箱。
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
var doc = app.documents.add(W, H, 72, "case-neon", NewDocumentMode.RGB, DocumentFill.WHITE);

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
    var cnt = n || 64;
    for (var a = 0; a < cnt; a++) {
        var th = a * Math.PI * 2 / cnt;
        pts.push([ccx + Math.cos(th) * r, ccy + Math.sin(th) * r]);
    }
    return pts;
}
function circle(ccx, ccy, r) { doc.selection.select(circlePts(ccx, ccy, r)); }
function ring(ccx, ccy, rOuter, rInner) {
    doc.selection.select(circlePts(ccx, ccy, rOuter));
    doc.selection.select(circlePts(ccx, ccy, rInner), SelectionType.DIMINISH);
}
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
function disc(ccx, ccy, r, colorFn, step, feather) {
    for (var rr = r; rr >= step; rr -= step) {
        circle(ccx, ccy, rr);
        if (feather) doc.selection.feather(feather);
        fill(colorFn(rr / r));
    }
}
function textLayer(name, contents, font, size, color, x, y, tracking) {
    var t = doc.artLayers.add();
    t.kind = LayerKind.TEXT;
    t.name = name;
    t.textItem.contents = contents;
    t.textItem.font = font;
    t.textItem.size = size;
    t.textItem.color = color;
    t.textItem.justification = Justification.CENTER;
    t.textItem.position = [x, y];
    t.textItem.tracking = tracking === undefined ? 0 : tracking;
    t.textItem.antiAliasMethod = AntiAlias.SMOOTH;
    return t;
}

// ---------- 1. 暗墙 ----------
var wall = newLayer("wall", BlendMode.NORMAL, 100);
rect(0, 0, W, H);
fill(C(16, 16, 22));
// 墙面斑驳
disc(400, 360, 420, function (t) {
    var p = Math.pow(t, 1.8);
    return C(lerp(34, 15, p), lerp(30, 15, p), lerp(40, 22, p));
}, 24, 0);
wall.applyGaussianBlur(18);

// 砖缝
var bricks = newLayer("bricks", BlendMode.MULTIPLY, 34);
for (var by = 0; by < H + 40; by += 64) {
    rect(0, by, W, by + 3);
    fill(C(40, 38, 46));
    var offset = ((by / 64) % 2 === 0) ? 0 : 60;
    for (var bx = -60 + offset; bx < W + 80; bx += 120) {
        rect(bx, by, bx + 2, by + 64);
        fill(C(40, 38, 46));
    }
}
bricks.applyGaussianBlur(1.6);

// 噪点
var grain = newLayer("grain", BlendMode.OVERLAY, 16);
rect(0, 0, W, H);
fill(C(128, 128, 128));
grain.applyAddNoise(14, NoiseDistribution.GAUSSIAN, true);
grain.applyGaussianBlur(0.5);

// ---------- 2. 灯管圆环 ----------
var tubeGlow = newLayer("tube-glow", BlendMode.SCREEN, 70);
ring(400, 360, 232, 214);
doc.selection.feather(24);
fill(C(0, 190, 255));
tubeGlow.applyGaussianBlur(26);

var tube = newLayer("tube", BlendMode.LINEARDODGE, 100);
ring(400, 360, 228, 220);
doc.selection.feather(2);
fill(C(120, 245, 255));
tube.applyGaussianBlur(2);

var tubeHot = newLayer("tube-hot", BlendMode.SCREEN, 95);
ring(400, 360, 226, 222);
doc.selection.feather(1);
fill(C(235, 255, 255));
tubeHot.applyGaussianBlur(1);

// ---------- 3. 霓虹字 ----------
var headline = "HTA";
var fontMain = "Arial-Black";
var baseY = 424;

var neonCore = textLayer("neon-core", headline, fontMain, 168, C(240, 255, 255), 400, baseY, 40);
// 核心字的胶囊化：轻微外发光
var coreGlow = neonCore.duplicate();
coreGlow.name = "neon-core-glow";
coreGlow.applyGaussianBlur(3);

var cyanGlow = neonCore.duplicate();
cyanGlow.name = "neon-cyan";
cyanGlow.applyGaussianBlur(16);
cyanGlow.blendMode = BlendMode.SCREEN;
cyanGlow.opacity = 92;

var cyanWide = neonCore.duplicate();
cyanWide.name = "neon-cyan-wide";
cyanWide.applyGaussianBlur(44);
cyanWide.blendMode = BlendMode.SCREEN;
cyanWide.opacity = 62;

var magWide = neonCore.duplicate();
magWide.name = "neon-magenta";
magWide.applyGaussianBlur(70);
magWide.blendMode = BlendMode.SCREEN;
magWide.opacity = 34;

var sub = textLayer("sub", "H A R N E S S   T O   A N Y T H I N G", "ArialMT", 15, C(255, 150, 235), 400, baseY + 132, 260);
sub.opacity = 92;
var subGlow = sub.duplicate();
subGlow.name = "sub-glow";
subGlow.applyGaussianBlur(12);
subGlow.blendMode = BlendMode.SCREEN;
subGlow.opacity = 70;

// ---------- 4. 环境光 ----------
var spill = newLayer("spill", BlendMode.SCREEN, 46);
circle(400, 360, 300);
doc.selection.feather(120);
fill(C(0, 90, 150));
spill.applyGaussianBlur(40);

var spillWarm = newLayer("spill-warm", BlendMode.SCREEN, 22);
circle(400, 420, 260);
doc.selection.feather(110);
fill(C(150, 20, 110));
spillWarm.applyGaussianBlur(44);

// ---------- 5. 上下压暗 ----------
var vTop = newLayer("v-top", BlendMode.MULTIPLY, 80);
rect(0, 0, W, 90);
doc.selection.feather(70);
fill(C(8, 8, 12));
var vBot = newLayer("v-bot", BlendMode.MULTIPLY, 80);
rect(0, H - 90, W, H);
doc.selection.feather(70);
fill(C(8, 8, 12));

app.refresh();
doc.saveAs(new File("__OUT__"), new PhotoshopSaveOptions(), false, Extension.LOWERCASE);
app.preferences.rulerUnits = oldUnits;
app.displayDialogs = oldDialogs;
"neon:" + doc.width.as("px") + "x" + doc.height.as("px") + " layers=" + doc.layers.length + " fillErrors=" + fillErrors + (lastFillError ? " last=" + lastFillError : "");
