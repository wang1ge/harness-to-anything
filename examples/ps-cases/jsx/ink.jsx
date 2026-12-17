#target photoshop
/*
  PSDEE case: ink wash landscape (v3)
  宣纸底 + 随机折线山脊（三层水墨）+ 云雾留白 + 朱砂日 + 竖排题字与印章。
  "__OUT__" is replaced by scripts\run-ps-case.ps1 with an absolute PSD path.
*/
app.bringToFront();
var oldUnits = app.preferences.rulerUnits;
app.preferences.rulerUnits = Units.PIXELS;
var oldDialogs = app.displayDialogs;
app.displayDialogs = DialogModes.NO;
var fillErrors = 0, lastFillError = "";

// 清理上一次遗留的案例文档，避免 PS 里标签堆积
for (var dd = app.documents.length - 1; dd >= 0; dd--) {
    var d0 = app.documents[dd];
    if (d0.name.indexOf("case-") === 0) {
        try { d0.close(SaveOptions.DONOTSAVECHANGES); } catch (eClose) { }
    }
}

var W = 800, H = 800;
var doc = app.documents.add(W, H, 72, "case-ink", NewDocumentMode.RGB, DocumentFill.WHITE);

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
function circle(ccx, ccy, r) {
    var pts = [];
    for (var a = 0; a < 64; a++) {
        var th = a * Math.PI * 2 / 64;
        pts.push([ccx + Math.cos(th) * r, ccy + Math.sin(th) * r]);
    }
    doc.selection.select(pts);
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
// 随机折线山脊：均值回归随机游走 + 两次平滑
function ridge(baseY, amp, rough) {
    var step = 10;
    var xs = [];
    var ys = [];
    var drift = 0;
    for (var x = -60; x <= W + 60; x += step) {
        drift = drift * 0.82 + rnd(-1, 1) * rough;
        drift = Math.max(-rough * 3.2, Math.min(rough * 3.2, drift));
        var y = baseY - amp * 0.5 - drift * amp * 0.32;
        xs.push(x);
        ys.push(y);
    }
    for (var pass = 0; pass < 1; pass++) {
        var sm = ys.slice(0);
        for (var i = 1; i < ys.length - 1; i++) {
            sm[i] = (ys[i - 1] + ys[i] * 2 + ys[i + 1]) / 4;
        }
        ys = sm;
    }
    return { x: xs, y: ys };
}
function mountain(baseY, amp, rough, color, opacity, blurv, noise) {
    var l = newLayer("mtn", BlendMode.NORMAL, opacity);
    var r = ridge(baseY, amp, rough);
    var pts = [];
    pts.push([-70, baseY + 260]);
    for (var i = 0; i < r.x.length; i++) {
        pts.push([r.x[i], r.y[i]]);
    }
    pts.push([W + 70, baseY + 260]);
    doc.selection.select(pts);
    doc.selection.feather(2.5);
    fill(color);
    if (noise) l.applyAddNoise(noise, NoiseDistribution.GAUSSIAN, true);
    if (blurv > 0) l.applyGaussianBlur(blurv);
    return l;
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
    t.textItem.antiAliasMethod = AntiAlias.SHARP;
    return t;
}

// ---------- 1. 宣纸 ----------
var paper = newLayer("paper", BlendMode.NORMAL, 100);
rect(0, 0, W, H);
fill(C(236, 229, 214));
var paperEdge = newLayer("paper-edge", BlendMode.MULTIPLY, 26);
rect(0, 0, W, H);
doc.selection.select([[-40, -40], [W + 40, -40], [W + 40, H + 40], [-40, H + 40]]);
doc.selection.select([[26, 22], [W - 26, 22], [W - 26, H - 22], [26, H - 22]], SelectionType.DIMINISH);
doc.selection.feather(40);
fill(C(150, 135, 110));
paperEdge.applyGaussianBlur(16);

var fibre = newLayer("fibre", BlendMode.MULTIPLY, 12);
rect(0, 0, W, H);
fill(C(200, 190, 172));
fibre.applyAddNoise(24, NoiseDistribution.GAUSSIAN, true);
fibre.applyGaussianBlur(0.8);

// ---------- 2. 朱砂日 ----------
var sunGlow = newLayer("sun-glow", BlendMode.SCREEN, 40);
circle(586, 176, 108);
doc.selection.feather(40);
fill(C(232, 120, 90));
sunGlow.applyGaussianBlur(26);

var sun = newLayer("sun", BlendMode.NORMAL, 78);
circle(586, 176, 44);
doc.selection.feather(1.5);
fill(C(200, 74, 58));

// ---------- 3. 远山 ----------
mountain(470, 120, 0.55, C(150, 144, 132), 38, 7, 10).name = "far-1";
mountain(520, 90, 0.45, C(120, 114, 104), 32, 9, 8).name = "far-2";

var mist1 = newLayer("mist-1", BlendMode.SCREEN, 62);
rect(-20, 470, W + 20, 560);
doc.selection.feather(55);
fill(C(236, 230, 218));
mist1.applyGaussianBlur(14);

// ---------- 4. 中山 ----------
mountain(580, 150, 0.8, C(82, 76, 68), 60, 4, 12).name = "mid-1";
mountain(640, 110, 0.65, C(60, 55, 50), 54, 6, 10).name = "mid-2";

var mist2 = newLayer("mist-2", BlendMode.SCREEN, 58);
rect(-20, 600, W + 20, 680);
doc.selection.feather(50);
fill(C(238, 232, 220));
mist2.applyGaussianBlur(12);

// ---------- 5. 近山 ----------
mountain(720, 130, 1.0, C(54, 48, 42), 74, 3, 10).name = "near";

// 皴法：近山中下部短笔触
var strokes = newLayer("brush-strokes", BlendMode.MULTIPLY, 26);
for (var s = 0; s < 70; s++) {
    var sx = rnd(20, W - 20);
    var sy = rnd(660, 752);
    var len = rnd(8, 30);
    rect(sx, sy, sx + rnd(1.2, 3.6), sy + len);
    doc.selection.feather(1.2);
    fill(C(30, 26, 22));
}
strokes.applyGaussianBlur(1.4);

// 水岸留白
var water = newLayer("water", BlendMode.SCREEN, 46);
rect(-20, 762, W + 20, 820);
doc.selection.feather(26);
fill(C(240, 235, 224));

// 飞白
var dry = newLayer("dry-brush", BlendMode.MULTIPLY, 14);
for (var d = 0; d < 14; d++) {
    var dx = rnd(0, W);
    var dy = rnd(300, 740);
    rect(dx, dy, dx + rnd(40, 140), dy + rnd(1, 2.4));
    doc.selection.feather(3);
    fill(C(70, 64, 56));
}
dry.applyGaussianBlur(2.4);

// ---------- 6. 题字与印章 ----------
var poem = textLayer("poem", "山水清音", "STKaiti", 38, C(28, 26, 24), 96, 150, 180);
poem.textItem.direction = Direction.VERTICAL;
poem.opacity = 90;

var poem2 = textLayer("poem-2", "云深不知处", "STKaiti", 22, C(48, 44, 40), 146, 176, 160);
poem2.textItem.direction = Direction.VERTICAL;
poem2.opacity = 78;

var seal = newLayer("seal", BlendMode.NORMAL, 88);
rect(66, 430, 122, 486);
fill(C(176, 44, 36));
seal.applyGaussianBlur(0.6);
var sealText = textLayer("seal-text", "印", "SimSun", 30, C(238, 226, 210), 94, 468, 0);
sealText.opacity = 92;

var sign = textLayer("sign", "丙午冬月", "STKaiti", 14, C(60, 56, 50), 96, 380, 120);
sign.textItem.direction = Direction.VERTICAL;
sign.opacity = 72;

var tone = newLayer("tone", BlendMode.MULTIPLY, 100);
rect(0, 0, W, H);
fill(C(252, 248, 240));

app.refresh();
doc.saveAs(new File("__OUT__"), new PhotoshopSaveOptions(), false, Extension.LOWERCASE);
app.preferences.rulerUnits = oldUnits;
app.displayDialogs = oldDialogs;
"ink:" + doc.width.as("px") + "x" + doc.height.as("px") + " layers=" + doc.layers.length + " fillErrors=" + fillErrors + (lastFillError ? " last=" + lastFillError : "");
