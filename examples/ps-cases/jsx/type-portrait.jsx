#target photoshop
/*
  PSDEE case: typographic portrait (v1)
  用彩色字母拼出人头剪影（头像由一排排字符构成），背景为暖色渐变 + 光晕。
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
var doc = app.documents.add(W, H, 72, "case-type-portrait", NewDocumentMode.RGB, DocumentFill.WHITE);
var cx = 400, cy = 380;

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
function ellipsePts(ccx, ccy, rx, ry, n) {
    var pts = [];
    var cnt = n || 56;
    for (var a = 0; a < cnt; a++) {
        var th = a * Math.PI * 2 / cnt;
        pts.push([ccx + Math.cos(th) * rx, ccy + Math.sin(th) * ry]);
    }
    return pts;
}
function circle(ccx, ccy, r) { doc.selection.select(circlePts(ccx, ccy, r)); }
function ellipse(ccx, ccy, rx, ry) { doc.selection.select(ellipsePts(ccx, ccy, rx, ry)); }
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
function inHead(x, y) {
    var dx = x - cx, dy = y - cy;
    if ((dx * dx) / (118 * 118) + (dy * dy) / (150 * 150) <= 1) return true;
    // 脖子
    if (x > cx - 34 && x < cx + 34 && y > cy + 120 && y < cy + 195) return true;
    // 肩膀
    var sx = (x - cx) / 215, sy = (y - (cy + 230)) / 95;
    if (sx * sx + sy * sy <= 1 && y > cy + 170) return true;
    return false;
}
function hsv(h, s, v) {
    h = ((h % 360) + 360) % 360;
    var c = v * s;
    var x = c * (1 - Math.abs(((h / 60) % 2) - 1));
    var m = v - c;
    var r = 0, g = 0, b = 0;
    if (h < 60) { r = c; g = x; }
    else if (h < 120) { r = x; g = c; }
    else if (h < 180) { g = c; b = x; }
    else if (h < 240) { g = x; b = c; }
    else if (h < 300) { r = x; b = c; }
    else { r = c; b = x; }
    return C((r + m) * 255, (g + m) * 255, (b + m) * 255);
}

// ---------- 1. 背景 ----------
var bg = newLayer("bg", BlendMode.NORMAL, 100);
rect(0, 0, W, H);
fill(C(14, 12, 20));
disc(cx, cy + 60, 560, function (t) {
    var p = Math.pow(t, 2.0);
    return C(lerp(52, 12, p), lerp(30, 10, p), lerp(46, 16, p));
}, 22, 0);
bg.applyGaussianBlur(16);

// 人物后方的暖色光晕
var halo = newLayer("halo", BlendMode.SCREEN, 34);
ellipse(cx, cy - 20, 240, 280);
doc.selection.feather(120);
fill(C(255, 120, 60));
halo.applyGaussianBlur(38);

// ---------- 2. 剪影底色（保证头像形状可读） ----------
var silhouette = newLayer("silhouette", BlendMode.NORMAL, 92);
ellipse(cx, cy, 118, 150);
fill(C(10, 8, 12));
rect(cx - 34, cy + 120, cx + 34, cy + 200);
fill(C(10, 8, 12));
ellipse(cx, cy + 240, 215, 100);
fill(C(10, 8, 12));

// ---------- 3. 彩色字符 ----------
var letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789#%&*+";
var gap = 15;
var textGroup = newLayer("type", BlendMode.NORMAL, 100);
textGroup.name = "type";
var count = 0;
for (var yy = cy - 152; yy <= cy + 320; yy += gap) {
    for (var xx = cx - 220; xx <= cx + 220; xx += gap) {
        if (!inHead(xx, yy)) continue;
        var lit = 1 - Math.abs(xx - (cx - 40)) / 300;
        var hgt = 1 - Math.abs(yy - (cy - 40)) / 420;
        var v = 0.62 + 0.38 * Math.max(0, Math.min(1, (lit * 0.55 + hgt * 0.45)));
        var hue = 205 + (xx - cx) * 0.55 + (yy - cy) * 0.18 + rnd(-14, 14);
        if (hue < 0) hue += 360;
        var ch = letters.charAt(Math.floor(rnd(0, letters.length)));
        var tl = doc.artLayers.add();
        tl.kind = LayerKind.TEXT;
        tl.name = "c" + count;
        tl.textItem.contents = ch;
        tl.textItem.font = "Arial-BoldMT";
        tl.textItem.size = rnd(10.5, 15.5);
        tl.textItem.color = hsv(hue, 0.72, 0.95 * v);
        tl.textItem.justification = Justification.CENTER;
        tl.textItem.position = [xx + rnd(-2, 2), yy + rnd(-2, 2)];
        tl.blendMode = BlendMode.LINEARDODGE;
        tl.opacity = 72 + 28 * v;
        count++;
    }
}
// 字符整体加一点点柔化：复制一份做辉光（不合并，保留可编辑）
var glowHalo = newLayer("type-glow", BlendMode.SCREEN, 38);
ellipse(cx, cy + 10, 210, 300);
doc.selection.feather(90);
fill(C(90, 150, 220));
glowHalo.applyGaussianBlur(30);
// 轮廓光：头顶与左肩
var rim = newLayer("rim", BlendMode.SCREEN, 45);
ellipse(cx - 6, cy - 18, 120, 152);
doc.selection.select(ellipsePts(cx - 6, cy - 18, 112, 144), SelectionType.DIMINISH);
doc.selection.feather(10);
fill(C(120, 190, 255));
rim.applyGaussianBlur(8);

// 底部渐隐
var fade = newLayer("fade", BlendMode.MULTIPLY, 100);
rect(0, 640, W, H);
doc.selection.feather(90);
fill(C(255, 255, 255));
// 用暗色压边
var fadeDark = newLayer("fade-dark", BlendMode.NORMAL, 100);
rect(0, 690, W, H);
doc.selection.feather(70);
fill(C(6, 5, 8));

// 颗粒
var grain = newLayer("grain", BlendMode.OVERLAY, 12);
rect(0, 0, W, H);
fill(C(128, 128, 128));
grain.applyAddNoise(9, NoiseDistribution.GAUSSIAN, true);
grain.applyGaussianBlur(0.4);

// 标题
var title = doc.artLayers.add();
title.kind = LayerKind.TEXT;
title.name = "title";
title.textItem.contents = "CHROMA";
title.textItem.font = "Arial-Black";
title.textItem.size = 46;
title.textItem.tracking = 120;
title.textItem.color = C(255, 255, 255);
title.textItem.justification = Justification.CENTER;
title.textItem.position = [cx - 160, 96];
title.textItem.antiAliasMethod = AntiAlias.SHARP;
title.opacity = 88;

var sub = doc.artLayers.add();
sub.kind = LayerKind.TEXT;
sub.name = "sub";
sub.textItem.contents = "T Y P O G R A P H I C   P O R T R A I T";
sub.textItem.font = "ArialMT";
sub.textItem.size = 12;
sub.textItem.tracking = 240;
sub.textItem.color = C(190, 210, 235);
sub.textItem.justification = Justification.CENTER;
sub.textItem.position = [cx - 175, 150];
sub.opacity = 70;

app.refresh();
doc.saveAs(new File("__OUT__"), new PhotoshopSaveOptions(), false, Extension.LOWERCASE);
app.preferences.rulerUnits = oldUnits;
app.displayDialogs = oldDialogs;
"type-portrait:" + doc.width.as("px") + "x" + doc.height.as("px") + " chars=" + count + " layers=" + doc.layers.length + " fillErrors=" + fillErrors + (lastFillError ? " last=" + lastFillError : "");
