using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Hta.Core;
using Microsoft.Win32;

namespace Hta.Photoshop;

/// <summary>
/// Photoshop 适配器（L0：COM + ExtendScript）。
/// 文档级操作用 COM（打开、读概览、走图层树、关文档），像素/格式相关的一律交给
/// DoJavaScript 里的 ExtendScript：那样只依赖 Adobe 的脚本 API，不用赌某个版本的 COM 签名。
/// </summary>
public sealed class PhotoshopAdapter : IAppAdapter
{
    public const string ProgId = "Photoshop.Application";
    private const string ProcessName = "Photoshop";

    private object? _app;
    private bool _created;
    private int? _launchedPid;
    private int _attachBudgetMs = 45_000;
    private string? _version;

    public string Name => "ps";
    public CapabilityPack Pack { get; }
    public string Layer => "L0";

    static PhotoshopAdapter() => Com.Trace = message => TraceLine(message);

    public PhotoshopAdapter()
    {
        Pack = CapabilityPack.Parse(LoadPackJson());
        if (int.TryParse(Environment.GetEnvironmentVariable("HTA_ATTACH_MS"), out var ms) && ms > 0)
        {
            _attachBudgetMs = Math.Min(ms, 120_000);
        }
    }

    private static string LoadPackJson()
    {
        using var stream = typeof(PhotoshopAdapter).Assembly.GetManifestResourceStream("Hta.Photoshop.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Photoshop.pack.json");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static void TraceLine(string message)
    {
        try
        {
            Console.Error.WriteLine($"[{DateTime.Now:HH:mm:ss.fff}] {message}");
        }
        catch
        {
            // 关掉控制台/管道断了的时候别把业务弄挂
        }
    }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        return Task.FromResult(Guarded(op, () => op switch
        {
            "info" => Info(),
            "open" => Open(args),
            "new" => NewDoc(args),
            "close" => Close(args),
            "export" => Export(args),
            "layers" => Layers(args),
            "text" => Text(args),
            "layer" => LayerOp(args),
            "group" => GroupOp(args),
            "transform" => Transform(args),
            "selection" => Selection(args),
            "fill" => Fill(args),
            "place" => Place(args),
            "canvas" => Canvas(args),
            "save" => Save(args),
            "image" => ImageOp(args),
            "adjust" => Adjust(args),
            "eval" => Eval(args),
            _ => throw new OpException($"ps 适配器没有 op {op}"),
        }));
    }

    private OpOutcome Guarded(string op, Func<OpOutcome> run)
    {
        try
        {
            // Photoshop 冷启动/忙的时候会弹 RPC_E_CALL_REJECTED，和 Office 一样先重试。
            return Retry(run, 30_000);
        }
        catch (Exception ex) when (ComErrors.IsStale(ComErrors.Unwrap(ex)))
        {
            TraceLine($"ps.{op} 时连接断了（{ComErrors.Unwrap(ex).Message.Trim()}），丢掉缓存重连一次");
            DropConnection();
            try
            {
                return Retry(run, 30_000);
            }
            catch (Exception ex2) when (ComErrors.IsStale(ComErrors.Unwrap(ex2)))
            {
                throw new OpException(
                    $"ps.{op} 时 Photoshop 连接断了，重连后仍然失败。看一眼 Photoshop 是不是卡在弹窗上" +
                    "（缺字体、颜色配置、崩溃恢复），处理掉再重试。", ex2);
            }
        }
        catch (OpException)
        {
            throw;
        }
        catch (COMException ex)
        {
            throw new OpException($"ps.{op} 失败：{OpEngine.Describe(ex)}");
        }
        catch (InvalidCastException ex)
        {
            throw new OpException($"ps.{op} 失败（类型不匹配）：{ex.Message}");
        }
    }

    private void DropConnection()
    {
        _created = false;
        _launchedPid = null;
        _version = null;
        if (_app is not null)
        {
            var app = _app;
            _app = null;
            try { Marshal.ReleaseComObject(app); } catch { }
        }
    }

    // ---------------- 连接 ----------------

    private object App()
    {
        if (_app is not null) return _app;

        // 低完整性进程连 Adobe 的 COM 服务器一律 0x80080005，早点给出能看懂的提示。
        if (Integrity.IsLow())
        {
            throw new OpException(
                "当前进程是低完整性，Photoshop 的 COM 服务器拒绝被拉起（0x80080005）。" +
                "用 scripts\\hta.cmd 或在正常的终端里跑 hta，别在受限沙箱里跑。");
        }

        var existing = Com.TryGetActive(ProgId, quiet: true);
        if (existing is not null)
        {
            _app = existing;
            _created = false;
            return _app;
        }

        // 进程已经在跑但 ROT 没登记（Photoshop 只是部分版本登记）：直接 Create 会连上既有实例。
        if (Process.GetProcessesByName(ProcessName).Length > 0)
        {
            var attached = TryCreate();
            if (attached is not null)
            {
                _app = attached;
                _created = false;
                TraceLine("Photoshop 在跑但 ROT 没命中，已用 CreateObject 附着既有实例");
                return _app;
            }

            var deadline = Environment.TickCount64 + 5_000;
            while (Environment.TickCount64 < deadline)
            {
                Thread.Sleep(300);
                var again = Com.TryGetActive(ProgId, quiet: true) ?? TryCreate();
                if (again is not null)
                {
                    _app = again;
                    _created = false;
                    return _app;
                }
            }
        }

        var exe = LocateExe()
                  ?? throw new OpException(
                      "找不到 Photoshop.exe。可以设环境变量 HTA_PS_EXE 指向它，或先把 Photoshop 打开再重试。");

        var before = Pids(ProcessName);
        using (Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true }))
        {
        }

        _launchedPid = FirstNewPid(before, ProcessName);
        _created = true;

        var wait = Environment.TickCount64 + _attachBudgetMs;
        while (Environment.TickCount64 < wait)
        {
            Thread.Sleep(400);
            var app = Com.TryGetActive(ProgId, quiet: true) ?? TryCreate();
            if (app is not null)
            {
                _app = app;
                _launchedPid ??= Pids(ProcessName).FirstOrDefault();
                TraceLine("Photoshop 已就绪");
                return _app;
            }

            var pid = _launchedPid;
            if (pid is not null)
            {
                var dialog = Com.DialogText(pid.Value);
                if (!string.IsNullOrWhiteSpace(dialog)) TraceLine($"Photoshop 弹窗：{dialog.Trim()}");
            }
        }

        throw new OpException(
            $"已启动 Photoshop（{exe}），但 {_attachBudgetMs} ms 内没能连上 COM。第一次启动比较慢，" +
            "或者它卡在弹窗上（缺字体/颜色配置/崩溃恢复）——看一眼屏幕处理掉，或者调大 HTA_ATTACH_MS 重试。");
    }

    private static object? TryCreate()
    {
        try
        {
            return Com.Create(ProgId);
        }
        catch (Exception ex)
        {
            TraceLine($"CreateObject({ProgId}) 没成：{ex.Message}");
            return null;
        }
    }

    // ---------------- op 实现 ----------------

    private OpOutcome Info()
    {
        var app = App();
        var count = DocCount(app);
        var data = new Dictionary<string, object?>
        {
            ["app"] = "Photoshop",
            ["version"] = Version(app),
            ["documents"] = count,
        };

        if (count > 0)
        {
            object? doc = null;
            try
            {
                doc = Com.Prop(app, "ActiveDocument");
                if (doc is null) return OpOutcome.Of(data);
                data["document"] = DescribeDocument(doc, includeLayers: true);
            }
            finally
            {
                if (doc is not null) { try { Marshal.ReleaseComObject(doc); } catch { } }
            }
        }

        return OpOutcome.Of(data);
    }

    private OpOutcome Open(Args args)
    {
        var path = Path.GetFullPath(args.StrReq("path"));
        if (!File.Exists(path))
        {
            throw new OpException($"文件不存在：{path}（ps.open 只打开现有文件；要新建用 ps.new）");
        }

        var app = App();
        var existing = FindOpen(app, path);
        if (existing is not null)
        {
            var name = Com.Text(Com.Prop(existing, "Name")) ?? Path.GetFileName(path);
            try { Marshal.ReleaseComObject(existing); } catch { }
            return OpOutcome.Of(new { doc = name, path, opened = "attached" },
                diff: $"附着已打开的文档 {name}");
        }

        object? doc = null;
        try
        {
            Com.Run(app, "Open", path);
            doc = Com.Prop(app, "ActiveDocument")
                  ?? throw new OpException($"Photoshop 打开了 {path}，但拿不到活动文档");
            var name = Com.Text(Com.Prop(doc, "Name")) ?? Path.GetFileName(path);
            return OpOutcome.Of(new { doc = name, path, opened = "open" }, diff: $"打开文档 {name}");
        }
        finally
        {
            if (doc is not null) { try { Marshal.ReleaseComObject(doc); } catch { } }
        }
    }

    private OpOutcome NewDoc(Args args)
    {
        var width = Math.Clamp(args.Int("width", 1000), 1, 300_000);
        var height = Math.Clamp(args.Int("height", 700), 1, 300_000);
        var resolution = Math.Clamp(args.Int("resolution", 72), 1, 2400);
        var name = args.Str("name") ?? "HTA";

        App();
        var js = "(function(){ app.preferences.rulerUnits = Units.PIXELS;"
                 + $" var d = app.documents.add({width}, {height}, {resolution}, \"{Escape(name)}\");"
                 + " return d.name; })()";
        var created = Script(js)?.Trim();
        return OpOutcome.Of(
            new { doc = string.IsNullOrWhiteSpace(created) ? name : created, width, height, resolution },
            diff: $"新建文档 {width}×{height} @{resolution}dpi");
    }

    private OpOutcome Close(Args args)
    {
        var save = args.Bool("save");
        App();
        var js = save
            ? "(function(){ var d = app.activeDocument; var n = d.name; d.close(SaveOptions.SAVECHANGES); return n; })()"
            : "(function(){ var d = app.activeDocument; var n = d.name; d.close(SaveOptions.DONOTSAVECHANGES); return n; })()";
        var name = Script(js)?.Trim();
        return OpOutcome.Of(new { closed = name ?? "", saved = save },
            diff: $"关闭文档 {name}{(save ? "（已保存）" : "（丢弃改动）")}");
    }

    private OpOutcome Export(Args args)
    {
        var outPath = Path.GetFullPath(args.StrReq("out"));
        var format = (args.Str("format") ?? "").Trim().TrimStart('.').ToLowerInvariant();
        if (format.Length == 0)
        {
            format = Path.GetExtension(outPath).TrimStart('.').ToLowerInvariant();
        }

        if (format == "jpeg") format = "jpg";
        if (format is not ("png" or "jpg"))
        {
            throw new OpException($"ps.export 只支持 png / jpg，拿到的是「{format}」");
        }

        if (!Path.HasExtension(outPath) || Path.GetExtension(outPath).TrimStart('.').ToLowerInvariant() is not ("png" or "jpg" or "jpeg"))
        {
            outPath = Path.ChangeExtension(outPath, format);
        }

        var quality = Math.Clamp(args.Int("quality", 10), 0, 12);
        var dir = Path.GetDirectoryName(outPath);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        App();
        var js = "(function(){"
                 + " var src = app.activeDocument;"
                 + " var copy = src.duplicate(\"hta-export\");"
                 + " var f = new File(" + Quote(outPath) + ");"
                 + (format == "png"
                     ? " var o = new PNGSaveOptions(); o.compression = 6;"
                     : $" var o = new JPEGSaveOptions(); o.quality = {quality}; o.embedColorProfile = true;")
                 + " copy.saveAs(f, o, true, Extension.LOWERCASE);"
                 + " var name = copy.name;"
                 + " copy.close(SaveOptions.DONOTSAVECHANGES);"
                 + " return f.fsName; })()";
        var written = Script(js)?.Trim();

        var file = new FileInfo(outPath);
        if (!file.Exists || file.Length == 0)
        {
            throw new OpException($"ps.export 跑完了但没看到文件：{outPath}");
        }

        return OpOutcome.Of(new
        {
            output = file.FullName,
            format,
            bytes = file.Length,
            js = string.IsNullOrWhiteSpace(written) ? null : written,
        }, diff: $"导出 {format} → {Path.GetFileName(file.FullName)}（{Math.Round(file.Length / 1024.0)} KB）");
    }

    private OpOutcome Layers(Args args)
    {
        var depth = Math.Clamp(args.Int("depth", 3), 1, 24);
        var app = App();
        object? doc = Com.Prop(app, "ActiveDocument")
                      ?? throw new OpException("当前没有打开的文档，先用 ps.open 或 ps.new");
        try
        {
            var layers = new List<object>();
            var root = Com.Prop(doc, "Layers");
            if (root is not null) WalkLayers(root, 1, depth, layers);
            return OpOutcome.Of(new { count = layers.Count, layers });
        }
        finally
        {
            try { Marshal.ReleaseComObject(doc); } catch { }
        }
    }

    private static void WalkLayers(object collection, int level, int maxDepth, List<object> output)
    {
        var count = Com.Int(Com.Prop(collection, "Count"));
        for (var i = 1; i <= count; i++)
        {
            object? layer = null;
            try
            {
                layer = Call(collection, "Item", 1, i);
                if (layer is null) continue;

                object? children = null;
                var isGroup = false;
                string? typename = null;
                try
                {
                    // LayerSet 即便还是空的（刚开始编组）也得算组：先按 Typename 认，认不出再退回「有子层」。
                    try { typename = Com.Text(Com.Prop(layer, "Typename")); } catch { }
                    children = Com.Prop(layer, "Layers");
                    var childCount = children is not null ? Com.Int(Com.Prop(children, "Count")) : 0;
                    isGroup = !string.IsNullOrWhiteSpace(typename)
                        ? typename!.Trim() == "LayerSet"
                        : childCount > 0;
                }
                catch (Exception ex)
                {
                    TraceLine($"读图层组失败（按普通图层算）：{ex.Message}");
                }

                output.Add(new
                {
                    name = Com.Text(Com.Prop(layer, "Name")) ?? "",
                    depth = level,
                    kind = isGroup ? "group" : "layer",
                    visible = Com.Bool(Com.Prop(layer, "Visible")) ?? true,
                    opacity = Num(Com.Prop(layer, "Opacity")),
                });

                if (isGroup && level < maxDepth)
                {
                    WalkLayers(children!, level + 1, maxDepth, output);
                }
            }
            finally
            {
                if (layer is not null) { try { Marshal.ReleaseComObject(layer); } catch { } }
            }
        }
    }

    private OpOutcome Eval(Args args)
    {
        // 长脚本放文件里更好维护：script 直接给代码，file 给 .jsx 路径（二选一，file 优先）。
        var js = "";
        var file = args.Str("file");
        if (!string.IsNullOrWhiteSpace(file))
        {
            var path = Path.GetFullPath(file);
            if (!File.Exists(path)) throw new OpException($"ps.eval 脚本文件不存在：{path}");
            js = File.ReadAllText(path);
            if (string.IsNullOrWhiteSpace(js)) throw new OpException($"ps.eval 脚本文件是空的：{path}");
        }
        else
        {
            js = args.StrReq("script");
        }

        var max = Math.Clamp(args.Int("max", 20_000), 1, 200_000);
        App();
        var result = Script(js) ?? "";
        var truncated = result.Length > max;
        if (truncated) result = result[..max];
        return OpOutcome.Of(new { result, chars = result.Length, truncated });
    }

    // ---------------- 深一点的 op：文字 / 图层 / 组 / 变换 / 选区 / 填充 / 置入 / 画布 ----------------

    private OpOutcome Text(Args args)
    {
        var action = (args.Str("action") ?? "add").Trim().ToLowerInvariant();
        if (action is not ("add" or "set"))
        {
            throw new OpException($"ps.text 的 action 只支持 add / set，拿到「{action}」");
        }

        var content = args.Str("content");
        var name = args.Str("name");
        var target = args.Str("layer");
        var font = args.Str("font");
        if (action == "set" && string.IsNullOrWhiteSpace(target) && string.IsNullOrWhiteSpace(name))
        {
            throw new OpException("ps.text action=set 要用 layer 指定图层名");
        }

        var body = new StringBuilder("var d = app.activeDocument; var l;");
        if (action == "set")
        {
            body.Append($"l = htaByName({Jq(target ?? name)});");
            body.Append("if (l.kind !== LayerKind.TEXT) throw new Error('不是文字图层：' + l.name);");
        }
        else
        {
            body.Append("l = d.artLayers.add(); l.kind = LayerKind.TEXT;");
            // 没给 name 时拿文字内容当层名，后续 ps.layer / ps.transform 可以直接用内容找层。
            var auto = string.IsNullOrWhiteSpace(name) ? (content ?? "text") : name!;
            auto = auto.Replace("\r", " ").Replace("\n", " ").Trim();
            if (auto.Length > 40) auto = auto.Substring(0, 40);
            if (auto.Length == 0) auto = "text";
            body.Append($"l.name = {Jq(auto)};");
        }

        body.Append("var ti = l.textItem;");
        if (content is not null) body.Append($"ti.contents = {Jq(content)};");
        if (!string.IsNullOrWhiteSpace(font)) body.Append($"ti.font = {Jq(font)};");
        if (args.Has("size")) body.Append($"ti.size = {Jnum(Dbl(args, "size", 48))};");
        if (args.Has("leading")) body.Append($"ti.leading = {Jnum(Dbl(args, "leading", 0))};");
        if (args.Has("tracking")) body.Append($"ti.tracking = {Jnum(Dbl(args, "tracking", 0))};");

        var color = NormalizeHex(args.Str("color"), "ps.text 的 color");
        if (color is not null)
        {
            body.Append($"var c = new SolidColor(); c.rgb.hexValue = {Jq(color)}; ti.color = c;");
        }

        var align = (args.Str("align") ?? "").Trim().ToLowerInvariant();
        if (align.Length > 0)
        {
            var just = align switch
            {
                "left" => "Justification.LEFT",
                "center" => "Justification.CENTER",
                "right" => "Justification.RIGHT",
                _ => throw new OpException($"ps.text 的 align 只支持 left / center / right，拿到「{align}」"),
            };
            body.Append($"ti.justification = {just};");
        }

        if (args.Has("x") && args.Has("y"))
        {
            body.Append($"ti.position = [{Jnum(Dbl(args, "x", 0))}, {Jnum(Dbl(args, "y", 0))}];");
        }

        body.Append("return htaS({ layer: htaSum(l), text: ti.contents });");
        var data = JsRun("text", body.ToString());
        return OpOutcome.Of(data, diff: action == "set" ? "改写文字层" : "新建文字层");
    }

    private OpOutcome LayerOp(Args args)
    {
        var action = (args.Str("action") ?? "select").Trim().ToLowerInvariant();
        var name = args.Str("name");
        var body = new StringBuilder("var d = app.activeDocument; var l;");

        if (action == "add")
        {
            body.Append("l = d.artLayers.add();");
            if (!string.IsNullOrWhiteSpace(name)) body.Append($"l.name = {Jq(name)};");
        }
        else
        {
            body.Append($"l = htaByName({Jq(args.Str("layer"))});");
        }

        switch (action)
        {
            case "add":
            case "select":
                body.Append("d.activeLayer = l;");
                break;
            case "duplicate":
                body.Append("l = l.duplicate();");
                if (!string.IsNullOrWhiteSpace(name)) body.Append($"l.name = {Jq(name)};");
                break;
            case "delete":
                body.Append("var gone = l.name; l.remove(); return htaS({ deleted: gone });");
                break;
            case "rename":
                if (string.IsNullOrWhiteSpace(name)) throw new OpException("ps.layer action=rename 要用 name 给新名字");
                body.Append($"l.name = {Jq(name)};");
                break;
            case "opacity":
                body.Append($"l.opacity = {Jnum(Math.Clamp(Dbl(args, "opacity", 100), 0, 100))};");
                break;
            case "blend":
            {
                var blend = (args.Str("blend") ?? "").Trim();
                if (blend.Length == 0) throw new OpException("ps.layer action=blend 要用 blend，例如 multiply");
                body.Append($"var bm = BlendMode[{Jq(blend.ToUpperInvariant())}];"
                            + $" if (bm === undefined) throw new Error('不认识的混合模式：' + {Jq(blend)}); l.blendMode = bm;");
                break;
            }
            case "visible":
                body.Append($"l.visible = {(args.Bool("visible", true) ? "true" : "false")};");
                break;
            case "move":
            {
                var dir = (args.Str("direction") ?? "top").Trim().ToLowerInvariant();
                var move = dir switch
                {
                    "top" => "l.move(l.parent, ElementPlacement.PLACEATBEGINNING);",
                    "bottom" => "l.move(l.parent, ElementPlacement.PLACEATEND);",
                    "up" or "down" => "var par = l.parent; var idx = 0;"
                                      + " for (var i = 0; i < par.layers.length; i++) { if (par.layers[i] === l) { idx = i; break; } }"
                                      + (dir == "up"
                                          ? " if (idx > 0) l.move(par.layers[idx - 1], ElementPlacement.PLACEBEFORE);"
                                          : " if (idx < par.layers.length - 1) l.move(par.layers[idx + 1], ElementPlacement.PLACEAFTER);"),
                    _ => throw new OpException($"ps.layer 的 direction 只支持 up / down / top / bottom，拿到「{dir}」"),
                };
                body.Append(move);
                break;
            }
            default:
                throw new OpException(
                    $"ps.layer 的 action 不支持「{action}」（可用 add / select / duplicate / delete / rename / opacity / blend / visible / move）");
        }

        body.Append("return htaS({ layer: htaSum(l) });");
        var data = JsRun("layer", body.ToString());
        return OpOutcome.Of(data, diff: $"图层 {action}");
    }

    private OpOutcome GroupOp(Args args)
    {
        var action = (args.Str("action") ?? "group").Trim().ToLowerInvariant();
        var name = args.Str("name");
        var target = args.Str("layer");
        var body = new StringBuilder("var d = app.activeDocument;");

        switch (action)
        {
            case "group":
                // 先找到目标层再造组：找不到层时不留空组。
                body.Append($"var l = htaByName({Jq(target)});");
                body.Append($"var s = d.layerSets.add(); s.name = {Jq(string.IsNullOrWhiteSpace(name) ? "组" : name)};");
                body.Append("l.move(s, ElementPlacement.INSIDE);");
                body.Append("return htaS({ set: s.name, layer: l.name });");
                break;
            case "ungroup":
                body.Append($"var s2 = htaByName({Jq(target)}); if (s2.typename !== 'LayerSet') throw new Error('不是组：' + s2.name);");
                body.Append("var parent = s2.parent; var moved = 0;"
                            + " for (var i = s2.layers.length - 1; i >= 0; i--) { s2.layers[i].move(parent, ElementPlacement.PLACEATBEGINNING); moved++; }");
                body.Append("var nm = s2.name; s2.remove(); return htaS({ ungrouped: nm, moved: moved });");
                break;
            case "merge_visible":
                body.Append("d.mergeVisibleLayers(); return htaS({ layers: d.layers.length, active: d.activeLayer.name });");
                break;
            case "flatten":
                body.Append("d.flatten(); return htaS({ layers: d.layers.length });");
                break;
            default:
                throw new OpException($"ps.group 的 action 只支持 group / ungroup / merge_visible / flatten，拿到「{action}」");
        }

        var data = JsRun("group", body.ToString());
        return OpOutcome.Of(data, diff: $"图层组 {action}");
    }

    private OpOutcome Transform(Args args)
    {
        var action = (args.Str("action") ?? "resize").Trim().ToLowerInvariant();
        var body = new StringBuilder("var d = app.activeDocument;");
        body.Append($"var l = htaByName({Jq(args.Str("layer"))}); var before = htaBounds(l);");

        switch (action)
        {
            case "resize":
            {
                // 这台 22.1 上 ArtLayer.resize(a, b) 就是「宽百分比, 高百分比」（传 AnchorPosition 会报
                // 错误 1243「参数 2 应为数值」），要等比缩放就两个都传同一个百分比。
                var pct = Jnum(Dbl(args, "percent", 100));
                body.Append($"l.resize({pct}, {pct});");
                break;
            }
            case "scale":
            {
                if (!args.Has("width") && !args.Has("height"))
                {
                    throw new OpException("ps.transform action=scale 要给 width 或 height（像素）");
                }

                // resize(宽%, 高%)：只给一边时另一边跟着等比。
                body.Append("var bw = before[2] - before[0]; var bh = before[3] - before[1]; var pw = 100, ph = 100;");
                if (args.Has("width")) body.Append($"pw = {Jnum(Dbl(args, "width", 0))} / bw * 100;");
                if (args.Has("height")) body.Append($"ph = {Jnum(Dbl(args, "height", 0))} / bh * 100;");
                if (!args.Has("width")) body.Append("pw = ph;");
                if (!args.Has("height")) body.Append("ph = pw;");
                body.Append("l.resize(pw, ph);");
                break;
            }
            case "rotate":
                body.Append($"l.rotate({Jnum(Dbl(args, "angle", 0))}, AnchorPosition.MIDDLECENTER);");
                break;
            case "flip":
            {
                var dir = (args.Str("direction") ?? "h").Trim().ToLowerInvariant();
                body.Append($"l.flip({(dir == "v" ? "Flip.VERTICAL" : "Flip.HORIZONTAL")});");
                break;
            }
            case "translate":
                body.Append($"l.translate({Jnum(Dbl(args, "dx", 0))}, {Jnum(Dbl(args, "dy", 0))});");
                break;
            default:
                throw new OpException($"ps.transform 的 action 只支持 resize / scale / rotate / flip / translate，拿到「{action}」");
        }

        body.Append("return htaS({ layer: htaSum(l), before: before });");
        var data = JsRun("transform", body.ToString());
        return OpOutcome.Of(data, diff: $"图层变换 {action}");
    }

    private OpOutcome Selection(Args args)
    {
        var action = (args.Str("action") ?? "all").Trim().ToLowerInvariant();
        var body = new StringBuilder("var d = app.activeDocument; var s = d.selection;");

        switch (action)
        {
            case "all":
                body.Append("s.selectAll();");
                break;
            case "none":
                body.Append("s.deselect();");
                break;
            case "invert":
                body.Append("s.invert();");
                break;
            case "feather":
                body.Append($"s.feather({Jnum(Dbl(args, "amount", 0))});");
                break;
            case "expand":
                body.Append($"s.expand({Jnum(Dbl(args, "amount", 0))});");
                break;
            case "contract":
                body.Append($"s.contract({Jnum(Dbl(args, "amount", 0))});");
                break;
            case "rect":
            case "ellipse":
            {
                var x = Dbl(args, "x", 0);
                var y = Dbl(args, "y", 0);
                var w = Dbl(args, "width", 0);
                var h = Dbl(args, "height", 0);
                if (w <= 0 || h <= 0) throw new OpException("ps.selection rect/ellipse 要给正的 width / height");
                var feather = Dbl(args, "feather", 0);
                body.Append($"var x = {Jnum(x)}, y = {Jnum(y)}, w = {Jnum(w)}, h = {Jnum(h)}, pts = [];");
                body.Append(action == "rect"
                    ? "pts = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]];"
                    : "for (var i = 0; i < 72; i++) { var a = i * Math.PI * 2 / 72;"
                      + " pts.push([x + w / 2 + Math.cos(a) * w / 2, y + h / 2 + Math.sin(a) * h / 2]); }");
                body.Append($"s.select(pts, SelectionType.REPLACE, {Jnum(feather)}, true);");
                break;
            }
            default:
                throw new OpException(
                    $"ps.selection 的 action 只支持 all / none / rect / ellipse / invert / feather / expand / contract，拿到「{action}」");
        }

        // 没有选区时读 s.bounds 会抛「错误 1302: 没有这种元素」，这里按「无选区」处理。
        body.Append("var b = null; try { b = s.bounds; } catch (e) { b = null; }"
                    + " return htaS({ action: " + Jq(action) + ","
                    + " bounds: b ? [htaPx(b[0]), htaPx(b[1]), htaPx(b[2]), htaPx(b[3])] : null });");
        var data = JsRun("selection", body.ToString());
        return OpOutcome.Of(data, diff: $"选区 {action}");
    }

    private OpOutcome Fill(Args args)
    {
        var hex = NormalizeHex(args.Str("color"), "ps.fill 的 color")
                  ?? throw new OpException("ps.fill 需要 color（6 位十六进制，例如 #FF8800）");
        var opacity = Math.Clamp(Dbl(args, "opacity", 100), 0, 100);
        var target = (args.Str("target") ?? "selection").Trim().ToLowerInvariant();
        if (target is not ("selection" or "canvas"))
        {
            throw new OpException($"ps.fill 的 target 只支持 selection / canvas，拿到「{target}」");
        }

        var mode = (args.Str("mode") ?? "normal").Trim().ToUpperInvariant();
        var body = new StringBuilder("var d = app.activeDocument;");
        body.Append($"var c = new SolidColor(); c.rgb.hexValue = {Jq(hex)};");
        body.Append($"var bm = ColorBlendMode[{Jq(mode)}];"
                    + $" if (bm === undefined) throw new Error('不认识的混合模式：' + {Jq(mode)});");
        if (target == "canvas") body.Append("d.selection.selectAll();");
        else
        {
            // 没有选区时直接 fill 会让 PS 弹「未选择任何像素」模态框：整条自动化就卡死在这儿。
            body.Append("var sb = d.selection.bounds;");
            body.Append("if (sb[2] - sb[0] <= 0 || sb[3] - sb[1] <= 0)"
                        + " throw new Error('当前没有选区：先用 ps.selection 建立选区，或改用 target=canvas');");
        }
        body.Append($"d.selection.fill(c, bm, {Jnum(opacity)}, false);");
        if (target == "canvas") body.Append("d.selection.deselect();");
        body.Append($"return htaS({{ color: {Jq(hex)}, opacity: {Jnum(opacity)}, target: {Jq(target)} }});");

        var data = JsRun("fill", body.ToString());
        return OpOutcome.Of(data, diff: $"填充 {hex}（{target}）");
    }

    private OpOutcome Place(Args args)
    {
        var path = Path.GetFullPath(args.StrReq("path"));
        if (!File.Exists(path))
        {
            throw new OpException($"文件不存在：{path}（ps.place 只置入现有图片/PSD）");
        }

        var body = new StringBuilder("var d = app.activeDocument;");
        body.Append($"var f = new File({Quote(path)}); if (!f.exists) throw new Error('文件不存在：' + f.fsName);");
        // Document.place() 在 22.1 上不存在（错误 24: d.place 不是函数），走 placeEvent 的 ActionDescriptor。
        body.Append("var ad = new ActionDescriptor(); ad.putPath(charIDToTypeID('null'), f);"
                    + " executeAction(charIDToTypeID('Plc '), ad, DialogModes.NO);");
        body.Append("var l = d.activeLayer; if (l.typename !== 'ArtLayer') throw new Error('置入后活动图层不是普通图层：' + l.name);");

        var name = args.Str("name");
        if (!string.IsNullOrWhiteSpace(name)) body.Append($"l.name = {Jq(name)};");

        if (args.Has("width") || args.Has("height"))
        {
            body.Append("var b = htaBounds(l); var cw = b[2] - b[0], ch = b[3] - b[1]; var pct = 100;");
            body.Append(args.Has("width")
                ? $"pct = {Jnum(Dbl(args, "width", 0))} / cw * 100;"
                : $"pct = {Jnum(Dbl(args, "height", 0))} / ch * 100;");
            // resize(宽%, 高%)：两个都传 pct 才是等比缩放。
            body.Append("l.resize(pct, pct);");
        }

        if (args.Has("x") || args.Has("y"))
        {
            body.Append("var b2 = htaBounds(l); var cx = (b2[0] + b2[2]) / 2, cy = (b2[1] + b2[3]) / 2;");
            body.Append($"l.translate({(args.Has("x") ? Jnum(Dbl(args, "x", 0)) : "cx")} - cx,"
                        + $" {(args.Has("y") ? Jnum(Dbl(args, "y", 0)) : "cy")} - cy);");
        }

        body.Append($"return htaS({{ layer: htaSum(l), path: {Jq(path.Replace('\\', '/'))} }});");
        var data = JsRun("place", body.ToString());
        return OpOutcome.Of(data, diff: $"置入 {Path.GetFileName(path)}");
    }

    private OpOutcome Canvas(Args args)
    {
        var action = (args.Str("action") ?? "image").Trim().ToLowerInvariant();
        var body = new StringBuilder("var d = app.activeDocument;");

        switch (action)
        {
            case "image":
            case "canvas":
            {
                var w = Dbl(args, "width", 0);
                if (w <= 0) throw new OpException($"ps.canvas action={action} 要给正的 width");
                body.Append($"var w = {Jnum(w)}; var h = {Jnum(args.Has("height") ? Dbl(args, "height", 0) : 0)};");
                body.Append(action == "image"
                    ? "if (!h) { h = Math.round(htaPx(d.height) * (w / htaPx(d.width))); }"
                    : "if (!h) { h = htaPx(d.height); }");
                if (action == "image")
                {
                    var res = args.Has("resolution") ? Dbl(args, "resolution", 72) : 0;
                    body.Append(res > 0
                        ? $"d.resizeImage(w, h, {Jnum(res)}, ResampleMethod.BICUBIC);"
                        : "d.resizeImage(w, h, null, ResampleMethod.BICUBIC);");
                }
                else
                {
                    var anchor = (args.Str("anchor") ?? "center").Trim().ToLowerInvariant();
                    var pos = anchor switch
                    {
                        "center" => "AnchorPosition.MIDDLECENTER",
                        "top" => "AnchorPosition.TOPCENTER",
                        "bottom" => "AnchorPosition.BOTTOMCENTER",
                        "left" => "AnchorPosition.MIDDLELEFT",
                        "right" => "AnchorPosition.MIDDLERIGHT",
                        "top-left" => "AnchorPosition.TOPLEFT",
                        "top-right" => "AnchorPosition.TOPRIGHT",
                        "bottom-left" => "AnchorPosition.BOTTOMLEFT",
                        "bottom-right" => "AnchorPosition.BOTTOMRIGHT",
                        _ => throw new OpException($"ps.canvas 的 anchor 不认识：「{anchor}」"),
                    };
                    body.Append($"d.resizeCanvas(w, h, {pos});");
                }

                break;
            }
            case "crop":
            {
                var x = Dbl(args, "x", 0);
                var y = Dbl(args, "y", 0);
                var w = Dbl(args, "width", 0);
                var h = Dbl(args, "height", 0);
                if (w <= 0 || h <= 0) throw new OpException("ps.canvas action=crop 要给正的 width / height");
                body.Append($"d.crop([{Jnum(x)}, {Jnum(y)}, {Jnum(x + w)}, {Jnum(y + h)}]);");
                break;
            }
            case "trim":
                body.Append("d.trim(TrimType.TRANSPARENT, true, true, true);");
                break;
            case "duplicate":
            {
                var name = args.Str("name");
                body.Append($"d = d.duplicate({Jq(string.IsNullOrWhiteSpace(name) ? "副本" : name)});");
                break;
            }
            default:
                throw new OpException($"ps.canvas 的 action 只支持 image / canvas / crop / trim / duplicate，拿到「{action}」");
        }

        body.Append("return htaS(htaDoc());");
        var data = JsRun("canvas", body.ToString());
        return OpOutcome.Of(data, diff: $"画布 {action}");
    }

    private OpOutcome Save(Args args)
    {
        var action = (args.Str("action") ?? "save").Trim().ToLowerInvariant();
        var body = new StringBuilder("var d = app.activeDocument;");

        if (action == "save")
        {
            body.Append("try { d.save(); } catch (e) { throw new Error('保存失败，文档可能还没命名（用 action=saveas 指定 path）：' + e.message); }");
        }
        else if (action == "saveas")
        {
            var path = args.StrReq("path").Trim();
            path = Path.GetFullPath(path);
            var ext = Path.GetExtension(path).TrimStart('.').ToLowerInvariant();
            var format = (args.Str("format") ?? ext).Trim().ToLowerInvariant();
            if (format is "jpeg") format = "jpg";
            if (format is not ("psd" or "png" or "jpg"))
            {
                throw new OpException($"ps.save 的 format 只支持 psd / png / jpg，拿到「{format}」");
            }

            var copy = args.Has("as_copy") ? args.Bool("as_copy", true) : true;
            body.Append($"var f = new File({Jq(path.Replace('\\', '/'))});");
            if (format == "png")
            {
                body.Append("var o = new PNGSaveOptions(); o.interlaced = false; o.compression = 6; d.saveAs(f, o, "
                            + (copy ? "true" : "false") + ");");
            }
            else if (format == "jpg")
            {
                var quality = Math.Clamp(args.Int("quality", 10), 0, 12);
                body.Append($"var o = new JPEGSaveOptions(); o.quality = {quality}; d.saveAs(f, o, "
                            + (copy ? "true" : "false") + ");");
            }
            else
            {
                body.Append("var o = new PhotoshopSaveOptions(); o.layers = true; d.saveAs(f, o, "
                            + (copy ? "true" : "false") + ");");
            }

            body.Append($"var r = htaDoc(); r.file = {Jq(path.Replace('\\', '/'))}; r.format = {Jq(format)}; return htaS(r);");
            var saved = JsRun("save", body.ToString());
            return OpOutcome.Of(saved, diff: $"另存 {format}：{Path.GetFileName(path)}");
        }
        else
        {
            throw new OpException($"ps.save 的 action 只支持 save / saveas，拿到「{action}」");
        }

        body.Append("var r = htaDoc(); r.file = String(d.fullName); r.format = 'psd'; return htaS(r);");
        var data = JsRun("save", body.ToString());
        return OpOutcome.Of(data, diff: "保存文档");
    }

    private OpOutcome ImageOp(Args args)
    {
        var action = (args.Str("action") ?? "rotate").Trim().ToLowerInvariant();
        var body = new StringBuilder("var d = app.activeDocument;");

        switch (action)
        {
            case "rotate":
            {
                var angle = Dbl(args, "angle", 0);
                if (angle == 0) throw new OpException("ps.image action=rotate 要给非零 angle（度）");
                body.Append($"d.rotateCanvas({Jnum(angle)});");
                break;
            }
            case "flip":
            {
                var dir = (args.Str("direction") ?? "h").Trim().ToLowerInvariant();
                body.Append(dir switch
                {
                    "h" or "horizontal" => "d.flipCanvas(Direction.HORIZONTAL);",
                    "v" or "vertical" => "d.flipCanvas(Direction.VERTICAL);",
                    _ => throw new OpException($"ps.image 的 direction 只支持 h / v，拿到「{dir}」"),
                });
                break;
            }
            default:
                throw new OpException($"ps.image 的 action 只支持 rotate / flip，拿到「{action}」");
        }

        body.Append("return htaS(htaDoc());");
        var data = JsRun("image", body.ToString());
        return OpOutcome.Of(data, diff: $"图像 {action}");
    }

    private OpOutcome Adjust(Args args)
    {
        var action = (args.Str("action") ?? "").Trim().ToLowerInvariant();
        if (action.Length == 0) throw new OpException("ps.adjust 要给 action（brightness / hue / desaturate / invert / equalize / threshold / posterize）");
        var body = new StringBuilder("var d = app.activeDocument; var a;");

        // 文字层为活动层时「色相/饱和度」「色调分离」这些像素级命令不可用（错误 8800）。
        // 这时自动落到第一个非文字层上调整——语义上「调色是调图像，不是调字」，
        // 并把实际被调的那层名字回写在结果里，脚本能看出是不是落到了预期层。
        body.Append(" var tgt = d.activeLayer;"
                    + " if (tgt && tgt.kind == LayerKind.TEXT) {"
                    + "   for (var i = 0; i < d.artLayers.length; i++) {"
                    + "     if (d.artLayers[i].kind != LayerKind.TEXT) { tgt = d.artLayers[i]; break; }"
                    + "   }"
                    + "   if (!tgt || tgt.kind == LayerKind.TEXT) throw new Error('文档里只有文字层，没有可调色的像素层');"
                    + "   d.activeLayer = tgt;"
                    + " }");

        // PS 22 的 DOM 已经把 Document.adjustXxx 全删了（typeof 是 undefined），
        // 只能用 ActionManager 直接跑菜单命令；没有对应 action id 的（去色）用等价参数替代。
        switch (action)
        {
            case "brightness":
                body.Append("a = new ActionDescriptor();"
                            + $" a.putInteger(charIDToTypeID('Brgh'), {(int)Math.Clamp(Dbl(args, "brightness", 0), -150, 150)});"
                            + $" a.putInteger(charIDToTypeID('Cntr'), {(int)Math.Clamp(Dbl(args, "contrast", 0), -100, 100)});"
                            + " executeAction(charIDToTypeID('BrgC'), a, DialogModes.NO);");
                break;
            case "hue":
                body.Append("a = new ActionDescriptor();"
                            + $" a.putInteger(charIDToTypeID('H   '), {(int)Math.Clamp(Dbl(args, "hue", 0), -180, 180)});"
                            + $" a.putInteger(charIDToTypeID('Strt'), {(int)Math.Clamp(Dbl(args, "saturation", 0), -100, 100)});"
                            + $" a.putInteger(charIDToTypeID('Lght'), {(int)Math.Clamp(Dbl(args, "lightness", 0), -100, 100)});"
                            + " executeAction(charIDToTypeID('HStr'), a, DialogModes.NO);");
                break;
            case "desaturate":
                body.Append("a = new ActionDescriptor();"
                            + " a.putInteger(charIDToTypeID('H   '), 0);"
                            + " a.putInteger(charIDToTypeID('Strt'), -100);"
                            + " a.putInteger(charIDToTypeID('Lght'), 0);"
                            + " executeAction(charIDToTypeID('HStr'), a, DialogModes.NO);");
                break;
            case "invert":
                body.Append("executeAction(charIDToTypeID('Invr'), new ActionDescriptor(), DialogModes.NO);");
                break;
            case "equalize":
                body.Append("executeAction(charIDToTypeID('Eqlz'), new ActionDescriptor(), DialogModes.NO);");
                break;
            case "threshold":
                body.Append("a = new ActionDescriptor();"
                            + $" a.putInteger(charIDToTypeID('Lvl '), {(int)Math.Clamp(Dbl(args, "level", 128), 1, 255)});"
                            + " executeAction(charIDToTypeID('Thrs'), a, DialogModes.NO);");
                break;
            case "posterize":
                body.Append("a = new ActionDescriptor();"
                            + $" a.putInteger(charIDToTypeID('PrsL'), {(int)Math.Clamp(Dbl(args, "levels", 4), 2, 255)});"
                            + " executeAction(charIDToTypeID('Pstr'), a, DialogModes.NO);");
                break;
            default:
                throw new OpException(
                    $"ps.adjust 的 action 只支持 brightness / hue / desaturate / invert / equalize / threshold / posterize，拿到「{action}」");
        }

        body.Append("var out = htaDoc(); out.adjustedLayer = d.activeLayer.name; return htaS(out);");
        var data = JsRun("adjust", body.ToString());
        return OpOutcome.Of(data, diff: $"调整 {action}");
    }

    // ---------------- 生命周期 ----------------

    public void Prewarm()
    {
        try
        {
            if (Process.GetProcessesByName(ProcessName).Length > 0) return;
            var exe = LocateExe();
            if (exe is null)
            {
                TraceLine("预热失败：找不到 Photoshop.exe");
                return;
            }

            using (Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true }))
            {
            }

            TraceLine("预热：已拉起 Photoshop.exe");
        }
        catch (Exception ex)
        {
            TraceLine($"预热失败（不影响后续请求）：{ex.Message}");
        }
    }

    public Task WarmUpAsync()
    {
        try
        {
            _ = App();
        }
        catch (Exception ex)
        {
            TraceLine($"预热失败（不影响后续请求）：{ex.Message}");
        }

        return Task.CompletedTask;
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        throw new OpException($"ps 适配器暂不支持探针 {kind}（用 ps.info / ps.layers 代替）");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        var names = new List<string>();
        var borrowed = _app is null;
        var app = _app ?? Com.TryGetActive(ProgId, quiet: true);
        if (app is null) return Task.FromResult<IReadOnlyList<string>>(names);

        object? documents = null;
        try
        {
            documents = Com.Prop(app, "Documents");
            var count = documents is null ? 0 : Com.Int(Com.Prop(documents, "Count"));
            for (var i = 1; i <= count; i++)
            {
                object? doc = null;
                try
                {
                    doc = Call(documents!, "Item", 1, i);
                    names.Add(Com.Text(Com.Prop(doc!, "Name")) ?? $"文档{i}");
                }
                finally
                {
                    if (doc is not null) { try { Marshal.ReleaseComObject(doc); } catch { } }
                }
            }
        }
        catch (Exception ex)
        {
            TraceLine($"枚举 Photoshop 文档失败：{OpEngine.Describe(ex)}");
        }
        finally
        {
            if (documents is not null) { try { Marshal.ReleaseComObject(documents); } catch { } }
            if (borrowed && app is not null) { try { Marshal.ReleaseComObject(app); } catch { } }
        }

        return Task.FromResult<IReadOnlyList<string>>(names);
    }

    public ValueTask DisposeAsync()
    {
        var app = _app;
        _app = null;
        if (app is null) return ValueTask.CompletedTask;

        if (_created)
        {
            // Photoshop 退出时只要还有未保存文档，就会弹「要在退出之前存储对文档“HTA”的更改吗?」。
            // 模态框没人点，进程就一直挂着；下一个附着到它的人（基准里的 111/112、137）全卡到超时。
            // 所以先按 DONOTSAVECHANGES 关掉本次拉起实例里的文档，再 Quit。
            try
            {
                Com.Run(app, "DoJavaScript",
                    "var ds = app.documents; for (var i = ds.length - 1; i >= 0; i--) " +
                    "{ try { ds[i].close(SaveOptions.DONOTSAVECHANGES); } catch (e) {} }");
            }
            catch (Exception ex)
            {
                TraceLine($"退出前关文档失败：{ex.Message}");
            }

            try
            {
                Com.Run(app, "Quit");
            }
            catch (Exception ex)
            {
                TraceLine($"Quit 调用返回：{ex.Message}");
            }
        }

        try { Marshal.ReleaseComObject(app); } catch { }
        _created = false;
        _launchedPid = null;
        _version = null;
        return ValueTask.CompletedTask;
    }

    // ---------------- 工具 ----------------

    private string? Script(string js)
    {
        var app = App();
        try
        {
            return Com.Text(Com.Run(app, "DoJavaScript", js));
        }
        catch (Exception ex)
        {
            // 只跑一次：DoJavaScript 里的脚本一旦在中间抛错，重放会把已经做完的那半段再做一遍
            // （实测会把图层组建两次）。报错直接透出 ExtendScript 的最内层消息。
            throw new OpException($"ps.eval 脚本报错：{Deepest(ex)}");
        }
    }

    private static string Deepest(Exception ex)
    {
        var seen = 0;
        while (ex.InnerException is not null && seen++ < 8) ex = ex.InnerException;
        return string.IsNullOrWhiteSpace(ex.Message) ? ex.GetType().Name : ex.Message;
    }

    // ---------------- JSX 辅助 ----------------

    private static readonly Lazy<string> JsHelpers = new(() =>
    {
        using var stream = typeof(PhotoshopAdapter).Assembly.GetManifestResourceStream("Hta.Photoshop.hta-js.jsx")
                           ?? throw new OpException("内嵌 JSX 工具丢失：Hta.Photoshop.hta-js.jsx");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    });

    /// <summary>把一段 JS 包成立即执行函数，前面接上共用的 hta-js 工具，要求它 return JSON 字符串。</summary>
    private JsonNode? JsRun(string op, string body)
    {
        var text = Script("(function(){ app.preferences.rulerUnits = Units.PIXELS;"
                          + JsHelpers.Value
                          + body
                          + " })()");
        if (string.IsNullOrWhiteSpace(text))
        {
            throw new OpException($"ps.{op} 脚本没有返回内容");
        }

        try
        {
            return JsonNode.Parse(text);
        }
        catch (Exception ex)
        {
            var preview = text.Length > 300 ? text[..300] : text;
            throw new OpException($"ps.{op} 返回的不是 JSON（{ex.Message}）：{preview}");
        }
    }

    private static string Jq(string? value) => value is null ? "null" : "\"" + Escape(value) + "\"";

    private static string Jnum(double value) => value.ToString("0.####", CultureInfo.InvariantCulture);

    private static string Jnum(double? value) => value.HasValue ? Jnum(value.Value) : "null";

    private static double Dbl(Args args, string name, double fallback)
    {
        var v = args.Raw(name);
        if (v.ValueKind == JsonValueKind.Number && v.TryGetDouble(out var d)) return d;
        if (v.ValueKind == JsonValueKind.String && double.TryParse(v.GetString(), NumberStyles.Float, CultureInfo.InvariantCulture, out var s)) return s;
        return fallback;
    }

    private static string? NormalizeHex(string? text, string what)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        var hex = text.Trim().TrimStart('#');
        if (hex.Length != 6 || !hex.All(Uri.IsHexDigit))
        {
            throw new OpException($"{what} 要是 6 位十六进制（例如 #FF8800），拿到「{text}」");
        }

        return hex.ToUpperInvariant();
    }

    private string Version(object app)
    {
        if (_version is not null) return _version;
        try
        {
            _version = Script("app.version")?.Trim();
        }
        catch (Exception ex)
        {
            TraceLine($"读 Photoshop 版本失败：{ex.Message}");
        }

        return _version ?? "unknown";
    }

    private static Dictionary<string, object?> DescribeDocument(object doc, bool includeLayers)
    {
        // Width/Height 在不同版本上有时是 UnitValue（.Value/.Unit），有时直接是 double。
        object? width = null, height = null;
        try { width = Com.Prop(doc, "Width"); } catch (Exception ex) { TraceLine($"读文档宽度失败：{ex.Message}"); }
        try { height = Com.Prop(doc, "Height"); } catch (Exception ex) { TraceLine($"读文档高度失败：{ex.Message}"); }

        var data = new Dictionary<string, object?>
        {
            ["name"] = Com.Text(Com.Prop(doc, "Name")),
            ["path"] = SafePath(doc),
            ["width"] = Measure(width),
            ["height"] = Measure(height),
            ["unit"] = MeasureUnit(width),
            ["resolution"] = Num(Com.Prop(doc, "Resolution")),
            ["mode"] = Com.Int(Com.Prop(doc, "Mode")),
        };

        if (includeLayers)
        {
            try
            {
                data["layers"] = Com.Int(Com.Prop(Com.Prop(doc, "Layers")!, "Count"));
            }
            catch (Exception ex)
            {
                TraceLine($"读图层数失败：{ex.Message}");
            }
        }

        return data;
    }

    private static string? SafePath(object doc)
    {
        try
        {
            return Com.Text(Com.Prop(doc, "FullName"));
        }
        catch (Exception ex)
        {
            TraceLine($"读文档路径失败（多半是还没保存过）：{ex.Message}");
            return null;
        }
    }

    private static int DocCount(object app)
    {
        try
        {
            var documents = Com.Prop(app, "Documents");
            return documents is null ? 0 : Com.Int(Com.Prop(documents, "Count"));
        }
        catch (Exception ex)
        {
            TraceLine($"读文档数失败：{ex.Message}");
            return 0;
        }
    }

    private static object? FindOpen(object app, string fullPath)
    {
        object? documents = null;
        try
        {
            documents = Com.Prop(app, "Documents");
            var count = documents is null ? 0 : Com.Int(Com.Prop(documents, "Count"));
            for (var i = 1; i <= count; i++)
            {
                object? doc = null;
                try
                {
                    doc = Call(documents!, "Item", 1, i);
                    var name = Com.Text(Com.Prop(doc!, "FullName"));
                    if (string.Equals(name, fullPath, StringComparison.OrdinalIgnoreCase)) return doc;
                }
                catch (Exception ex)
                {
                    TraceLine($"比较已打开文档失败：{ex.Message}");
                }

                if (doc is not null) { try { Marshal.ReleaseComObject(doc); } catch { } }
            }
        }
        finally
        {
            if (documents is not null) { try { Marshal.ReleaseComObject(documents); } catch { } }
        }

        return null;
    }

    private static object? Call(object target, string name, int total, params object?[] args)
    {
        var padded = new object?[total];
        for (var i = 0; i < total; i++) padded[i] = i < args.Length ? args[i] : Type.Missing;
        return target.GetType().InvokeMember(name, System.Reflection.BindingFlags.InvokeMethod, null, target, padded);
    }

    private static T Retry<T>(Func<T> action, int budgetMs)
    {
        var deadline = Environment.TickCount64 + budgetMs;
        while (true)
        {
            try
            {
                return action();
            }
            catch (COMException ex) when (IsBusy(ex) && Environment.TickCount64 < deadline)
            {
                Thread.Sleep(250);
            }
        }
    }

    private static bool IsBusy(Exception ex) => ex is COMException com
        && com.HResult is unchecked((int)0x80010001)   // RPC_E_CALL_REJECTED
            or unchecked((int)0x8001010A);            // RPC_E_SERVERCALL_RETRYLATER

    private static double Num(object? value) => value switch
    {
        null => 0,
        double d => Math.Round(d, 2),
        float f => Math.Round(f, 2),
        decimal m => Math.Round((double)m, 2),
        IConvertible c => Math.Round(c.ToDouble(CultureInfo.InvariantCulture), 2),
        _ => 0,
    };

    /// <summary>宽高可能是 double，也可能是带 .Value 的 UnitValue；两种都认。</summary>
    private static double? Measure(object? value)
    {
        if (value is null) return null;
        if (value is double or float or decimal or int or short or long) return Num(value);
        try
        {
            var inner = Com.Prop(value, "Value");
            return inner is null ? null : Num(inner);
        }
        catch (Exception ex)
        {
            TraceLine($"读 UnitValue.Value 失败：{ex.Message}");
            return null;
        }
    }

    private static int? MeasureUnit(object? value)
    {
        if (value is null || value is double or float or decimal or int) return null;
        try
        {
            return Com.Int(Com.Prop(value, "Unit"));
        }
        catch
        {
            return null;
        }
    }

    private static string Escape(string text) => text.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "").Replace("\n", "\\n");

    private static string Quote(string path) => "\"" + Escape(path.Replace('\\', '/')) + "\"";

    private static string? LocateExe()
    {
        var fromEnv = Environment.GetEnvironmentVariable("HTA_PS_EXE");
        if (!string.IsNullOrWhiteSpace(fromEnv) && File.Exists(fromEnv)) return fromEnv;

        foreach (var root in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
        {
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using var baseKey = RegistryKey.OpenBaseKey(root, view);
                    using var key = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Photoshop.exe");
                    var value = key?.GetValue(null) as string;
                    if (!string.IsNullOrWhiteSpace(value))
                    {
                        value = value.Trim('"');
                        if (File.Exists(value)) return value;
                    }
                }
                catch
                {
                    // 读不到就试下一个根
                }
            }
        }

        return null;
    }

    private static HashSet<int> Pids(string processName)
    {
        var result = new HashSet<int>();
        foreach (var p in Process.GetProcessesByName(processName))
        {
            try { result.Add(p.Id); } catch { }
            finally { p.Dispose(); }
        }

        return result;
    }

    private static int? FirstNewPid(HashSet<int> before, string processName)
    {
        foreach (var p in Process.GetProcessesByName(processName))
        {
            try
            {
                if (!before.Contains(p.Id)) return p.Id;
            }
            finally
            {
                p.Dispose();
            }
        }

        return null;
    }
}
