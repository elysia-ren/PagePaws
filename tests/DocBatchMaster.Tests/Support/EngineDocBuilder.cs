using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Tests.Support;

/// <summary>集成测试用：通过真实引擎现场构造/检查测试文档（全部经生产路径 WordComHost）。</summary>
internal static class EngineDocBuilder
{
    public static void Build(WordComHost host, string path, Action<dynamic> build)
    {
        host.RunAsync<bool>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Add();
            try
            {
                build((object)doc);
                doc.SaveAs2(FileName: path, FileFormat: 12);
            }
            finally
            {
                try { doc.Close(0); } catch { /* 引擎可能已崩溃 */ }
            }
            return true;
        }).GetAwaiter().GetResult();
    }

    public static T Inspect<T>(WordComHost host, string path, Func<dynamic, T> inspect)
    {
        return host.RunAsync<T>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic doc = app.Documents.Open(path, ReadOnly: true, AddToRecentFiles: false, NoEncodingDialog: true);
            try
            {
                return inspect((object)doc);
            }
            finally
            {
                try { doc.Close(0); } catch { /* 引擎可能已崩溃 */ }
            }
        }).GetAwaiter().GetResult();
    }

    public static byte[] OnePixelPng() =>
    [
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
        0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
        0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
        0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
        0x42, 0x60, 0x82,
    ];
}
