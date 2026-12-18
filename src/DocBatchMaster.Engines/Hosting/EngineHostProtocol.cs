using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>UI → 引擎宿主的一行 JSON 请求。</summary>
public sealed class EngineHostRequest
{
    public int Id { get; set; }

    /// <summary>execute / cancel / engine_info / shutdown。</summary>
    public string Op { get; set; } = "execute";

    /// <summary>处理器 Id（execute 时必填）。</summary>
    public string? Processor { get; set; }

    /// <summary>参数对象的 JSON。</summary>
    public JsonElement? Options { get; set; }

    public string? File { get; set; }

    public string? OriginalPath { get; set; }

    public string? OutputDirectory { get; set; }

    /// <summary>cancel 要取消的 execute 请求 id。</summary>
    public int? TargetId { get; set; }
}

/// <summary>引擎宿主 → UI 的一行 JSON 响应。</summary>
public sealed class EngineHostResponse
{
    public int Id { get; set; }

    /// <summary>result / progress / error / cancelled / cancel_ack / engine_info / shutdown_ack。</summary>
    public string Type { get; set; } = "result";

    public bool Ok { get; set; }

    public bool Skipped { get; set; }

    public string? Message { get; set; }

    public string? OutputFilePath { get; set; }

    /// <summary>progress 消息的阶段。</summary>
    public string? Phase { get; set; }

    public string? Error { get; set; }

    /// <summary>engine_info 消息：实际启动的引擎。</summary>
    public string? Product { get; set; }

    public string? Version { get; set; }

    public int ProcessId { get; set; }

    /// <summary>引擎全部受管进程 PID（engine_status 被动查询返回；WPS 可能有多个）。</summary>
    public int[]? ProcessIds { get; set; }

    /// <summary>引擎实例代数：每次启动/回收递增，用于判断是否发生过重启。</summary>
    public int Generation { get; set; }
}

/// <summary>宿主进程的 JSON 行协议序列化设置（两端共用，保证字段名一致）。</summary>
public static class EngineHostJson
{
    public static readonly JsonSerializerOptions Options = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        DefaultIgnoreCondition = JsonIgnoreCondition.Never,
    };

    public static string Serialize<T>(T value) => JsonSerializer.Serialize(value, Options);

    public static T? Deserialize<T>(string json) => JsonSerializer.Deserialize<T>(json, Options);
}
