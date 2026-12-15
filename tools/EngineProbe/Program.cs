#nullable disable
using System.Diagnostics;
using System.Management;
using System.Text;
using DocBatchMaster.Engines.Com;

// 引擎实测工具（开发计划 M1.2）。逐项执行 10 项检查并打印结构化结果。
// 全部 COM 操作走生产路径 WordComHost；经 EngineHandle.App（internal，见 Engines.csproj 的 InternalsVisibleTo）
// 用 dynamic 访问，规避嵌入式互操作类型的编译期身份问题。枚举值直接用原始数值（来源：docs/引擎兼容性记录.md 核对过的常量）。

Console.OutputEncoding = Encoding.UTF8;
var reuseSamples = args.Contains("--reuse");
var prepareOnly = args.Contains("--prepare");
args = args.Where(a => a != "--reuse" && a != "--prepare").ToArray();
var workDir = args.Length > 0 ? Path.GetFullPath(args[0]) : Path.Combine(Path.GetTempPath(), "dbm-m12");
Directory.CreateDirectory(workDir);

var arch = IntPtr.Size == 8 ? "x64" : "x86";
var results = new List<(int No, string Name, string Verdict, string Detail)>();

void Log(string message) => Console.WriteLine(message);

void Record(int no, string name, Func<string> body)
{
    var sw = Stopwatch.StartNew();
    try
    {
        var detail = body();
        var verdict = detail.StartsWith("FAIL", StringComparison.Ordinal) || detail.Contains("FAIL") || detail.Contains("ERR(")
            ? "FAIL"
            : "PASS";
        results.Add((no, name, verdict, detail));
        Log($"[C{no}] {verdict,-4} ({sw.ElapsedMilliseconds,5} ms) {name} | {detail}");
    }
    catch (Exception ex)
    {
        results.Add((no, name, "FAIL", ex.Message));
        Log($"[C{no}] FAIL ({sw.ElapsedMilliseconds,5} ms) {name} | 异常: {ex.Message}");
    }
}

Log($"ARCH={arch} WORKDIR={workDir}");
var detect = EngineProbe.Detect();
Log($"PROBE 64位视图={detect.Server64 ?? "无"}");
Log($"PROBE 32位视图={detect.Server32 ?? "无"}");

var beforeAll = EngineProcs();
Log($"PRE    自动化进程={Desc(beforeAll.Where(p => p.IsAutomation).Select(p => $"{p.Name}#{p.Pid}"))}；后台进程={Desc(beforeAll.Where(p => !p.IsAutomation).Select(p => $"{p.Name}#{p.Pid}"))}");

var pngPath = Path.Combine(workDir, "dot.png");
File.WriteAllBytes(pngPath, OnePixelPng());

var pidTimeline = new List<string>();

using (var host = new WordComHost(TimeSpan.FromSeconds(60)))
{
    // ───────────────────────── C1 激活 ─────────────────────────
    var info = new EngineInfo("无", "无", 0);
    Record(1, "激活", () =>
    {
        info = host.GetEngineInfoAsync().GetAwaiter().GetResult();
        var newAuto = EngineProcs()
            .Where(p => p.IsAutomation && beforeAll.All(b => b.Pid != p.Pid))
            .Select(p => $"{p.Name}#{p.Pid}").ToList();
        pidTimeline.Add($"启动后 pid={info.ProcessId}");
        return $"product={info.Product} version={info.Version} 宿主认领pid={info.ProcessId} 新增自动化进程=[{Desc(newAuto)}]";
    });
    if (info.ProcessId == 0 && info.Product != "无")
    {
        Log("       ⚠ 未找到新进程：引擎可能复用了已存在的进程（WPS 单实例模式，风险 R2）");
    }

    // ───────────────────────── C3 弹窗与宏安全设置 ─────────────────────────
    Record(3, "DisplayAlerts/ScreenUpdating/AutomationSecurity", () =>
        host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            var parts = new List<string>();
            TrySet("DisplayAlerts", () => app.DisplayAlerts = 0);           // wdAlertsNone
            TrySet("ScreenUpdating", () => app.ScreenUpdating = false);
            TrySet("AutomationSecurity", () => app.AutomationSecurity = 3); // msoAutomationSecurityForceDisable
            return string.Join("; ", parts);

            void TrySet(string name, Action set)
            {
                try { set(); parts.Add($"{name}=ok"); }
                catch (Exception ex) { parts.Add($"{name}=ERR({Trim(ex.Message)})"); }
            }
        }).GetAwaiter().GetResult());

    // ───────────────────────── 造测试样本 ─────────────────────────
    if (!reuseSamples)
    {
    Log("[造样本] 正在用引擎生成测试文档…");
    // 每个样本单独一个任务：WPS 在造组合/画布形状时可能直接崩溃，
    // 崩溃只影响这一个样本，宿主会在下一个任务自动重启引擎。
    Sample("basic.docx", d => d.Content.Text = "ALPHA_BODY_TOKEN 前后都有普通正文。");

    Sample("headerbox.docx", d =>
    {
        d.Content.Text = "正文。";
        dynamic sec = d.Sections[1];
        dynamic header = sec.Headers[1];                       // wdHeaderFooterPrimary
        dynamic box = header.Shapes.AddTextbox(1, 10f, 10f, 130f, 40f, header.Range);
        box.TextFrame.TextRange.Text = "ALPHA_HBOX_TOKEN";
    });

    Sample("group.docx", d =>
    {
        d.Content.Text = "正文。";
        dynamic shapes = d.Shapes;
        var one = shapes.AddTextbox(1, 10f, 10f, 120f, 40f, d.Content);
        one.Name = "GRP_ONE";
        var two = shapes.AddTextbox(1, 10f, 60f, 120f, 40f, d.Content);
        two.TextFrame.TextRange.Text = "ALPHA_GROUP_TOKEN";
        two.Name = "GRP_TWO";

        // 第一次尝试：强类型。新插入的文本框默认绕排可能不允许组合，先把两个都改成"浮于文字上方"再组合
        try
        {
            dynamic app = one.Application;
            app.ScreenUpdating = true;
            Word.Shape oneT = one;
            Word.Shape twoT = two;
            oneT.WrapFormat.Type = Word.WdWrapType.wdWrapNone;
            twoT.WrapFormat.Type = Word.WdWrapType.wdWrapNone;
            Word.ShapeRange sr = shapes.Range(new object[] { "GRP_ONE", "GRP_TWO" });
            sr.Group();
            Console.WriteLine("[造样本] 组合成功（强类型 + 修改绕排）");
            return;
        }
        catch (Exception ex) { Console.WriteLine($"[造样本] 组合失败（强类型+绕排）：{Trim(ex.Message)}"); }

        // 兜底：画布（Canvas）。生产代码要同时处理 GroupItems 和 CanvasItems——这正是这个样本要发现的事
        try
        {
            shapes.AddCanvas(10f, 120f, 220f, 120f, d.Content);
            dynamic canvas = shapes[shapes.Count];
            dynamic item = canvas.CanvasItems.AddTextbox(1, 5f, 5f, 110f, 30f);
            item.TextFrame.TextRange.Text = "ALPHA_CANVAS_TOKEN";
            Console.WriteLine("[造样本] 画布方案可用");
        }
        catch (Exception ex) { throw new InvalidOperationException($"组合与画布都失败: {Trim(ex.Message)}"); }
    });

    Sample("footnotes.docx", d =>
    {
        d.Content.Text = "带脚注的正文。";
        d.Footnotes.Add(d.Content, Type.Missing, "ALPHA_FNOTE_TOKEN");
    });

    Sample("evenodd.docx", d =>
    {
        // 属性真名是 OddAndEvenPagesHeaderFooter（元数据里核实），dynamic 绑定下不可达（探针的 DLR 限制），走强类型
        Word.Document typed = d;
        typed.PageSetup.OddAndEvenPagesHeaderFooter = -1;      // 启用奇偶页不同
        dynamic sec = d.Sections[1];
        sec.Headers[1].Range.Text = "ALPHA_ODD_TOKEN";
        sec.Headers[3].Range.Text = "ALPHA_EVEN_TOKEN";        // wdHeaderFooterEvenPages
        d.Content.Text = "正文。";
    });

    // 加密样本：用引擎自己的 SaveAs2 加上打开密码
    Sample("encrypted.docx", d =>
    {
        d.Content.Text = "SECRET_BODY";
        d.SaveAs2(FileName: Path.Combine(workDir, "encrypted.docx"), FileFormat: 12, Password: "dbm-test-123");
    }, skipDefaultSave: true);

    // 修订样本
    Sample("revisions.docx", d =>
    {
        d.TrackRevisions = -1;
        d.Content.InsertAfter(" TRK_TOKEN 正文。");
    });
    }

    void Sample(string fileName, Action<dynamic> build, bool skipDefaultSave = false)
    {
        try
        {
            host.RunAsync<object>((handle, _) =>
            {
                dynamic app = handle.App;
                dynamic d = app.Documents.Add();
                try
                {
                    build(d);
                    if (!skipDefaultSave) d.SaveAs2(FileName: Path.Combine(workDir, fileName), FileFormat: 12);
                }
                finally
                {
                    try { d.Close(0); } catch { /* 引擎可能已经崩溃 */ }
                }
                return null;
            }).GetAwaiter().GetResult();
            Log($"[造样本] {fileName} 完成");
        }
        catch (Exception ex)
        {
            Log($"[造样本] {fileName} 失败：{Trim(ex.Message)}");
        }
    }
    if (!File.Exists(Path.Combine(workDir, "corrupt.docx")))
        File.WriteAllText(Path.Combine(workDir, "corrupt.docx"), "PK\u0003\u0004" + new string('\xFF', 400));
    if (prepareOnly)
    {
        Log("[造样本] 完成，--prepare 模式结束");
        return 0;
    }

    // ───────────────────────── C4 加密文档与哨兵密码 ─────────────────────────
    Record(4, "加密文档（哨兵密码防弹窗）", () =>
    {
        var encrypted = Path.Combine(workDir, "encrypted.docx");
        var wrong = host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = null;
            try
            {
                doc = app.Documents.Open(encrypted, ReadOnly: false, AddToRecentFiles: false, PasswordDocument: "dbm-no-prompt", NoEncodingDialog: true);
                return "FAIL: 用错误密码竟然打开了";
            }
            catch (Exception ex) { return $"错误密码被拒 hresult=0x{ex.HResult:X8} msg={Trim(ex.Message)}"; }
            finally { try { doc?.Close(0); } catch { /* 没打开成功就没有可关的 */ } }
        }).GetAwaiter().GetResult();

        var right = host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Open(encrypted, ReadOnly: true, AddToRecentFiles: false, PasswordDocument: "dbm-test-123", NoEncodingDialog: true);
            try { return Convert.ToString(doc.Content.Text)?.Contains("SECRET_BODY") == true ? "正确密码可打开" : "FAIL: 打开了但内容不对"; }
            finally { doc.Close(0); }
        }).GetAwaiter().GetResult();

        return $"{wrong}；{right}";
    });

    // ───────────────────────── C5 深度替换覆盖面 ─────────────────────────
    Record(5, "替换覆盖（正文/页眉文本框/组合形状/脚注/奇偶页眉）", () =>
    {
        foreach (var name in new[] { "basic", "headerbox", "group", "footnotes", "evenodd" })
        {
            var file = Path.Combine(workDir, name + ".docx");
            if (!File.Exists(file)) { Console.WriteLine($"[C5] 跳过 {name}（样本未生成）"); continue; }
            try { ReplaceAll(host, file); }
            catch (Exception ex) { Console.WriteLine($"[C5] {name} 替换过程异常: {Trim(ex.Message)}"); }
        }

        return host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            var parts = new List<string>();
            Verify("basic", d => Convert.ToString(d.Content.Text)?.Contains("BETA_BODY_TOKEN") == true ? "覆盖" : "FAIL: 正文未替换");
            Verify("headerbox", d =>
            {
                var steps = new List<string>();
                try
                {
                    dynamic sections = d.Sections; steps.Add("Sections");
                    dynamic section = sections[1]; steps.Add("Sections[1]");
                    dynamic header = section.Headers[1]; steps.Add("Headers[1]");
                    dynamic shapes = header.Shapes; steps.Add("Shapes");
                    var count = (int)shapes.Count; steps.Add($"Count={count}");
                    for (var i = 1; i <= count; i++)
                    {
                        dynamic shape = shapes[i]; steps.Add($"[{i}]");
                        // 先试 IDispatch（dynamic），再试强类型接口：定位 E_FAIL 到底发生在哪种绑定上
                        try { steps.Add($"Type(dyn)={(int)shape.Type}"); }
                        catch (Exception ex2) { steps.Add($"Type(dyn)={Trim(ex2.Message)}"); }
                        try
                        {
                            Word.Shape typed = shape;
                            steps.Add($"Type(typed)={(int)typed.Type}");
                            steps.Add($"Name(typed)={typed.Name}");
                            var text = Convert.ToString(typed.TextFrame.TextRange.Text) ?? "";
                            steps.Add($"读文本(typed)=ok({Trim(text)})");
                            if (text.Contains("BETA_HBOX_TOKEN")) return "覆盖(强类型)";
                        }
                        catch (Exception ex2) { steps.Add($"强类型: {Trim(ex2.Message)}"); }
                    }
                    return "FAIL: 页眉文本框未替换";
                }
                catch (Exception ex)
                {
                    return $"ERR(走到 {string.Join("→", steps)} 后: {Trim(ex.Message)})";
                }
            });
            Verify("group", d =>
            {
                dynamic shapes = d.Shapes;
                for (var i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic shape = shapes[i];
                    var type = (int)shape.Type;
                    if (type == (int)Office.MsoShapeType.msoGroup)          // 6
                    {
                        dynamic items = shape.GroupItems;
                        for (var j = 1; j <= (int)items.Count; j++)
                        {
                            if (Convert.ToString(items[j].TextFrame.TextRange.Text)?.Contains("BETA_GROUP_TOKEN") == true) return "覆盖(组合)";
                        }
                    }
                    else if (type == (int)Office.MsoShapeType.msoCanvas)    // 20
                    {
                        dynamic items = shape.CanvasItems;
                        for (var j = 1; j <= (int)items.Count; j++)
                        {
                            if (Convert.ToString(items[j].TextFrame.TextRange.Text)?.Contains("BETA_CANVAS_TOKEN") == true) return "覆盖(画布)";
                        }
                    }
                    else if (type == (int)Office.MsoShapeType.msoTextBox)   // 17：组合失败时 GRP_TWO 还是独立文本框
                    {
                        if (Convert.ToString(shape.TextFrame.TextRange.Text)?.Contains("BETA_GROUP_TOKEN") == true) return "覆盖(独立文本框)";
                    }
                }
                return "FAIL: 组合/画布内文字未替换";
            });
            Verify("footnotes", d => Convert.ToString(d.Footnotes[1].Range.Text)?.Contains("BETA_FNOTE_TOKEN") == true ? "覆盖" : "FAIL: 脚注未替换");
            Verify("evenodd", d =>
                Convert.ToString(d.Sections[1].Headers[1].Range.Text)?.Contains("BETA_ODD_TOKEN") == true &&
                Convert.ToString(d.Sections[1].Headers[3].Range.Text)?.Contains("BETA_EVEN_TOKEN") == true ? "覆盖" : "FAIL: 页眉未替换");
            return string.Join("; ", parts);

            void Verify(string name, Func<dynamic, string> probe)
            {
                dynamic doc = null;
                try
                {
                    doc = app.Documents.Open(Path.Combine(workDir, name + ".docx"), ReadOnly: true, AddToRecentFiles: false, NoEncodingDialog: true);
                    parts.Add($"{name}={probe(doc)}");
                }
                catch (Exception ex)
                {
                    var frame = (ex.StackTrace ?? "").Split('\n').FirstOrDefault(l => l.Contains("Program.cs"))?.Trim() ?? "";
                    parts.Add($"{name}=ERR({ex.GetType().Name}: {Trim(ex.Message)} @ {Trim(frame)})");
                }
                finally { try { doc?.Close(0); } catch { } }
            }
        }).GetAwaiter().GetResult();
    });

    // ───────────────────────── C6 修订 ─────────────────────────
    Record(6, "修订文档", () =>
        host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Open(Path.Combine(workDir, "revisions.docx"), ReadOnly: false, AddToRecentFiles: false, NoEncodingDialog: true);
            try
            {
                var before = (int)doc.Revisions.Count;
                var tracked = Convert.ToBoolean(doc.TrackRevisions) ? "修订仍开启" : "修订已关闭(打开时丢了设置)";
                FindReplaceIn(doc.Content, "TRK_TOKEN", "DONE_TRK");
                doc.Save();
                var afterEdit = (int)doc.Revisions.Count;
                var replaced = Convert.ToString(doc.Content.Text)?.Contains("DONE_TRK") == true ? "替换生效" : "替换未生效";
                return $"打开时修订数={before}，{tracked}；替换保存后修订数={afterEdit}，{replaced}";
            }
            finally { doc.Close(0); }
        }).GetAwaiter().GetResult());

    // ───────────────────────── C7 转 PDF ─────────────────────────
    Record(7, "导出 PDF", () =>
    {
        var pdf = Path.Combine(workDir, "basic.pdf");
        try { File.Delete(pdf); } catch { }
        var sw = Stopwatch.StartNew();
        host.RunAsync<object>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Open(Path.Combine(workDir, "basic.docx"), ReadOnly: true, AddToRecentFiles: false, NoEncodingDialog: true);
            try
            {
                doc.ExportAsFixedFormat(OutputFileName: pdf, ExportFormat: 17, OpenAfterExport: false, OptimizeFor: 0, Range: 0,
                    Item: 0, IncludeDocProps: false, KeepIRM: true, CreateBookmarks: 0, DocStructureTags: true, BitmapMissingFonts: true, UseISO19005_1: false);
            }
            finally { doc.Close(0); }
            return null;
        }).GetAwaiter().GetResult();
        sw.Stop();
        return File.Exists(pdf) ? $"已生成 {new FileInfo(pdf).Length:N0} 字节，耗时 {sw.ElapsedMilliseconds} ms" : "FAIL: 引擎未报错但 PDF 不存在";
    });

    // ───────────────────────── C8 排版成员 ─────────────────────────
    Record(8, "排版成员抽查", () =>
        host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Add();
            var parts = new List<string>();
            try
            {
                try { doc.Content.ParagraphFormat.LineSpacingRule = 1; parts.Add("ParagraphFormat=ok"); }
                catch (Exception ex) { parts.Add($"ParagraphFormat=ERR({Trim(ex.Message)})"); }
                try { doc.Content.Font.NameFarEast = "宋体"; parts.Add($"Font.NameFarEast=ok(读回{doc.Content.Font.NameFarEast})"); }
                catch (Exception ex) { parts.Add($"Font.NameFarEast=ERR({Trim(ex.Message)})"); }
                try
                {
                    doc.Tables.Add(doc.Content, 2, 2);
                    var style = doc.Tables[1].Style;
                    parts.Add($"Table.Style=ok({style?.GetType().Name})");
                }
                catch (Exception ex) { parts.Add($"Table.Style=ERR({Trim(ex.Message)})"); }
                try { doc.Shapes.AddTextEffect(0, "DEMO", "Arial", 20f, -1, 0, 10f, 10f, doc.Content); parts.Add("AddTextEffect=ok"); }
                catch (Exception ex) { parts.Add($"AddTextEffect=ERR({Trim(ex.Message)})"); }
                try { doc.Shapes.AddPicture(pngPath, false, true, doc.Content); parts.Add("AddPicture=ok"); }
                catch (Exception ex) { parts.Add($"AddPicture=ERR({Trim(ex.Message)})"); }
                return string.Join("; ", parts);
            }
            finally { doc.Close(0); }
        }).GetAwaiter().GetResult());

    // ───────────────────────── C9 损坏文档与自愈 ─────────────────────────
    Record(9, "损坏文档与自愈", () =>
    {
        var pidBefore = host.Engine?.ProcessId ?? 0;
        var openResult = host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = null;
            try
            {
                doc = app.Documents.Open(Path.Combine(workDir, "corrupt.docx"), ReadOnly: false, AddToRecentFiles: false, NoEncodingDialog: true);
                return "FAIL: 损坏文档竟然打开了";
            }
            catch (Exception ex) { return $"损坏文档被拒 hresult=0x{ex.HResult:X8} msg={Trim(ex.Message)}"; }
            finally { try { doc?.Close(0); } catch { } }
        }).GetAwaiter().GetResult();

        var next = host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Open(Path.Combine(workDir, "basic.docx"), ReadOnly: true, AddToRecentFiles: false, NoEncodingDialog: true);
            try { return Convert.ToString(doc.Content.Text)?.Contains("BETA_BODY_TOKEN") == true ? "下一个文件正常" : "FAIL: 下一文件内容不对"; }
            finally { doc.Close(0); }
        }).GetAwaiter().GetResult();

        var pidAfter = host.Engine?.ProcessId ?? 0;
        pidTimeline.Add($"损坏文档后 pid={pidAfter}" + (pidBefore != pidAfter ? "（引擎已自动重启）" : "（引擎存活）"));
        return $"{openResult}；{next}";
    });

    // ───────────────────────── C10 连续 50 文件 ─────────────────────────
    Record(10, "连续 50 文件批次", () =>
    {
        var sw = Stopwatch.StartNew();
        host.RunAsync<object>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic docs = app.Documents;
            for (var i = 1; i <= 50; i++)
            {
                dynamic d = docs.Add();
                try
                {
                    d.Content.Text = $"BATCH_TOKEN{i} 第{i}个文件。";
                    d.SaveAs2(FileName: Path.Combine(workDir, $"batch_{i:00}.docx"), FileFormat: 12);
                }
                finally { d.Close(0); }
            }
            return null;
        }).GetAwaiter().GetResult();
        var created = sw.ElapsedMilliseconds;

        sw.Restart();
        for (var i = 1; i <= 50; i++)
        {
            var file = Path.Combine(workDir, $"batch_{i:00}.docx");
            host.RunAsync<object>((handle, _) =>
            {
                dynamic app = handle.App;
                dynamic doc = app.Documents.Open(file, ReadOnly: false, AddToRecentFiles: false, NoEncodingDialog: true);
                try { FindReplaceIn(doc.Content, $"BATCH_TOKEN{i}", $"DONE_TOKEN{i}"); doc.Save(); }
                finally { doc.Close(0); }
                return null;
            }).GetAwaiter().GetResult();
        }
        var processed = sw.ElapsedMilliseconds;

        var sampled = host.RunAsync<string>((handle, _) =>
        {
            dynamic app = handle.App;
            var bad = new List<int>();
            foreach (var i in new[] { 1, 13, 25, 37, 50 })
            {
                dynamic doc = app.Documents.Open(Path.Combine(workDir, $"batch_{i:00}.docx"), ReadOnly: true, AddToRecentFiles: false, NoEncodingDialog: true);
                try { if (Convert.ToString(doc.Content.Text)?.Contains($"DONE_TOKEN{i}") != true) bad.Add(i); }
                finally { doc.Close(0); }
            }
            return bad.Count == 0 ? "抽查 5 个全部正确" : $"FAIL: 抽查未通过 {string.Join(',', bad)}";
        }).GetAwaiter().GetResult();

        var disposeSw = Stopwatch.StartNew();
        host.Dispose();
        disposeSw.Stop();

        Thread.Sleep(500);
        var residue = Desc(EngineProcs().Where(p => p.IsAutomation).Select(p => $"{p.Name}#{p.Pid}"));
        residue = residue.Length == 0 ? "无残留" : residue;

        var backgroundSurvived = EngineProcs().Where(p => !p.IsAutomation).Select(p => $"{p.Name}#{p.Pid}").ToList();

        pidTimeline.Add($"关闭宿主用时 {disposeSw.ElapsedMilliseconds} ms");
        return $"建 50 个 {created} ms，逐个处理 {processed} ms；{sampled}；关闭宿主 {disposeSw.ElapsedMilliseconds} ms；自动化进程残留={residue}；后台进程={(backgroundSurvived.Count > 0 ? Desc(backgroundSurvived) : "无")}";
    });
}

// ───────────────────────── C2 进程模型（汇总在最后） ─────────────────────────
Record(2, "进程模型", () =>
{
    var afterAll = EngineProcs();
    var disappeared = beforeAll
        .Where(b => afterAll.All(a => a.Pid != b.Pid))
        .Select(p => $"{p.Name}#{p.Pid}").ToList();
    var timeline = string.Join(" → ", pidTimeline);
    return $"pid 时间线：{timeline}；既有进程消失=[{Desc(disappeared)}]（用户未开文档时应为空）";
});

Log("");
Log("==== 汇总 ====");
foreach (var (no, name, verdict, detail) in results)
{
    Log($"C{no,-2} {verdict,-4} {name} | {detail}");
}
return results.Any(r => r.Verdict == "FAIL") ? 1 : 0;

// ───────────────────────── helpers ─────────────────────────

static string Desc<T>(IEnumerable<T> items) => string.Join(", ", items);

static string Trim(string message) => message.Length > 90 ? message[..90] + "…" : message;

static List<(int Pid, string Name, string Cmd, bool IsAutomation)> EngineProcs()
{
    var rows = new List<(int Pid, string Name, string Cmd, bool IsAutomation)>();
    using var searcher = new ManagementObjectSearcher("SELECT ProcessId, Name, CommandLine FROM Win32_Process WHERE Name='WINWORD.EXE' OR Name='wps.exe'");
    using var found = searcher.Get();
    foreach (ManagementObject row in found)
    {
        using (row)
        {
            var cmd = Convert.ToString(row["CommandLine"]) ?? "";
            var name = Convert.ToString(row["Name"]) ?? "";
            rows.Add((Convert.ToInt32(row["ProcessId"]), name, cmd, cmd.Contains("automation", StringComparison.OrdinalIgnoreCase)));
        }
    }
    return rows;
}

static void FindReplaceIn(dynamic range, string find, string replace)
{
    dynamic f = range.Find;
    f.ClearFormatting();
    f.Replacement.ClearFormatting();
    f.Text = find;
    f.Replacement.Text = replace;
    f.Forward = true;
    f.Wrap = 1;                    // wdFindContinue
    f.Format = false;
    f.MatchCase = false;
    f.MatchWholeWord = false;
    f.MatchWildcards = false;
    f.MatchSoundsLike = false;
    f.MatchAllWordForms = false;
    f.MatchByte = true;
    f.IgnoreSpace = true;
    f.IgnorePunct = false;
    f.Execute(Replace: 2);         // wdReplaceAll
}

static bool ReplaceAll(WordComHost host, string file)
{
    return host.RunAsync<bool>((handle, _) =>
    {
        dynamic app = handle.App;
        dynamic doc = app.Documents.Open(file, ReadOnly: false, AddToRecentFiles: false, NoEncodingDialog: true);
        try
        {
            // 假设：ScreenUpdating=false 时，含文字的形状布局被搁置，TextFrame/TextRange 访问会 E_FAIL
            app.ScreenUpdating = true;
            var hit = false;
            foreach (dynamic story in doc.StoryRanges)
            {
                dynamic current = story;
                while (current != null)
                {
                    FindReplaceIn(current, "ALPHA_", "BETA_");
                    hit = true;
                    dynamic next = current.NextStoryRange;
                    current = next;
                }
            }

            ReplaceInShapes(doc.Shapes, ref hit);
            dynamic sections = doc.Sections;
            for (var s = 1; s <= (int)sections.Count; s++)
            {
                dynamic section = sections[s];
                for (var kind = 1; kind <= 3; kind++)     // Primary / FirstPage / EvenPages
                {
                    // 不存在的页眉/页脚（如未启用首页不同/奇偶页不同）也会给出 Shapes 集合，
                    // 里面的"形状"一碰就 E_FAIL——必须先查 Exists（M1.2 实测发现）
                    dynamic header = section.Headers[kind];
                    if (Convert.ToBoolean(header.Exists)) ReplaceInShapes(header.Shapes, ref hit);
                    dynamic footer = section.Footers[kind];
                    if (Convert.ToBoolean(footer.Exists)) ReplaceInShapes(footer.Shapes, ref hit);
                }
            }

            if (hit) doc.Save();
            return hit;
        }
        finally { doc.Close(0); }

        void ReplaceInShapes(dynamic shapes, ref bool hit)
        {
            int count;
            try { count = (int)shapes.Count; }
            catch (Exception ex) { Console.WriteLine($"[替换] Shapes.Count 异常: {Trim(ex.Message)}"); return; }
            for (var i = 1; i <= count; i++)
            {
                try { ReplaceInShape(shapes[i], ref hit); }
                catch (Exception ex)
                {
                    var name = "?"; var type = -1;
                    try { name = shapes[i].Name; type = (int)shapes[i].Type; } catch { }
                    Console.WriteLine($"[替换] 形状 {i}/{count} (Name={name}, Type={type}) 异常: {Trim(ex.Message)}");
                }
            }
        }

        void ReplaceInShape(dynamic shape, ref bool hit)
        {
            // 页眉里的形状必须用强类型接口访问；另外用 Documents.Open(Visible:false) 打开的文档，
            // 页眉形状的 Type/TextFrame 会 E_FAIL——不能用 Visible:false 参数，靠 app.Visible=false 隐藏窗口。
            Word.Shape s = shape;
            var type = (int)s.Type;
            if (type == (int)Office.MsoShapeType.msoGroup)              // 6
            {
                Word.GroupShapes items = s.GroupItems;
                for (var i = 1; i <= (int)items.Count; i++)
                {
                    try { ReplaceInShape(items[i], ref hit); }
                    catch (Exception ex) { Console.WriteLine($"[替换] 组内形状 {i} 异常: {Trim(ex.Message)}"); }
                }
                return;
            }
            if (type == (int)Office.MsoShapeType.msoCanvas)             // 20：画布不是组合，但里面的文字同样要替换
            {
                Word.CanvasShapes items = s.CanvasItems;
                for (var i = 1; i <= (int)items.Count; i++)
                {
                    try { ReplaceInShape(items[i], ref hit); }
                    catch (Exception ex) { Console.WriteLine($"[替换] 画布内形状 {i} 异常: {Trim(ex.Message)}"); }
                }
                return;
            }
            Word.TextFrame frame = s.TextFrame;
            if ((int)frame.HasText == 0) return;
            var before = Convert.ToString(frame.TextRange.Text) ?? "";
            if (!before.Contains("ALPHA_")) return;

            try
            {
                FindReplaceInShape(frame.TextRange, m => Console.WriteLine($"[替换] {tag(s)} {m}"));
            }
            catch (Exception ex)
            {
                // 退路：读文本 → 字符串替换 → 写回
                Console.WriteLine($"[替换] {tag(s)} Execute 失败({Trim(ex.Message)})，改用文本回写");
                frame.TextRange.Text = before.Replace("ALPHA_", "BETA_");
                Console.WriteLine($"[替换] {tag(s)} 回写后={Trim(Convert.ToString(frame.TextRange.Text) ?? "")}");
            }
            hit = true;
        }

        static string tag(Word.Shape s)
        {
            try { return $"形状(Type={(int)s.Type}, Name={s.Name})"; }
            catch { return "形状(Type/Name 不可读)"; }
        }

        // 形状内的查找逐步定位：哪一步 E_FAIL 一目了然。
        static void FindReplaceInShape(dynamic textRange, Action<string> log)
        {
            dynamic f = textRange.Find;
            f.ClearFormatting();
            f.Replacement.ClearFormatting();
            f.Text = "ALPHA_";
            f.Replacement.Text = "BETA_";
            f.Forward = true;
            f.Wrap = 0;                    // wdFindStop
            var ok = f.Execute(Replace: 2);         // wdReplaceAll
            log($"Execute={ok}");
        }
    }).GetAwaiter().GetResult();
}

// 1×1 PNG
static byte[] OnePixelPng() =>
[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
    0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
    0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
    0x42, 0x60, 0x82,
];
