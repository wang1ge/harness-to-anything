// HTA 的 Photoshop 共用 JSX：拼 JSON、找图层、读像素边界。
// 这些函数会被拼在每个 op 生成的脚本前面，所以只放无副作用的工具，别在这里动文档。

function htaQ(s) {
    s = String(s);
    var out = '"';
    for (var i = 0; i < s.length; i++) {
        var c = s.charAt(i);
        if (c === '\\') out += '\\\\';
        else if (c === '"') out += '\\"';
        else if (c === '\n') out += '\\n';
        else if (c === '\r') out += '\\r';
        else if (c === '\t') out += '\\t';
        else out += c;
    }
    return out + '"';
}

function htaS(v) {
    if (v === null || v === undefined) return 'null';
    if (typeof v === 'number') return isFinite(v) ? String(v) : 'null';
    if (typeof v === 'boolean') return v ? 'true' : 'false';
    if (typeof v === 'string') return htaQ(v);
    if (v instanceof Array) {
        var a = [];
        for (var i = 0; i < v.length; i++) a.push(htaS(v[i]));
        return '[' + a.join(',') + ']';
    }
    var p = [];
    for (var k in v) {
        if (!v.hasOwnProperty(k)) continue;
        p.push(htaQ(k) + ':' + htaS(v[k]));
    }
    return '{' + p.join(',') + '}';
}

// 宽高、bounds 里的元素可能是 number，也可能是带 .value 的 UnitValue。
function htaPx(u) {
    if (u === null || u === undefined) return null;
    if (typeof u === 'number') return u;
    return (typeof u.value === 'number') ? u.value : null;
}

function htaBounds(l) {
    var b = l.bounds;
    return [htaPx(b[0]), htaPx(b[1]), htaPx(b[2]), htaPx(b[3])];
}

// 按名字递归找图层（组里的也找）。找不到返回 null。
function htaFind(coll, name) {
    for (var i = 0; i < coll.length; i++) {
        var l = coll[i];
        if (l.name === name) return l;
        if (l.typename === 'LayerSet') {
            var hit = htaFind(l.layers, name);
            if (hit) return hit;
        }
    }
    return null;
}

function htaByName(name) {
    var d = app.activeDocument;
    var l = name ? htaFind(d.layers, name) : d.activeLayer;
    if (!l) throw new Error('找不到图层：' + name);
    return l;
}

function htaSum(l) {
    var o = { name: l.name, type: l.typename, visible: l.visible, opacity: l.opacity };
    if (l.typename === 'ArtLayer') {
        o.kind = String(l.kind);
        o.bounds = htaBounds(l);
    } else {
        o.count = l.layers.length;
    }
    return o;
}

function htaDoc() {
    var d = app.activeDocument;
    return {
        name: d.name,
        width: htaPx(d.width),
        height: htaPx(d.height),
        resolution: d.resolution,
        mode: String(d.mode),
        layers: d.layers.length
    };
}
