using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using Serilog;

namespace DocBatchMaster.Core.Pipeline;

/// <summary>流水线里的一步：选了哪个处理器，以及它的参数。</summary>
public sealed record PipelineStep(IFileProcessor Processor, object Options);

/// <summary>一个文件的最终结果。<see cref="FinalPath"/> 是最后一步产出的文件；失败时是已经产生的中间文件。</summary>
public sealed record FileBatchResult(BatchInput Input, FileOutcome Outcome, string Message, string? FinalPath);

/// <summary>实时进度。每处理完一个文件汇报一次。</summary>
public sealed record BatchProgress(int CurrentIndex, int TotalCount, FileBatchResult Result);

public sealed record BatchSummary(IReadOnlyList<FileBatchResult> Results, bool WasCancelled)
{
    public int CountOf(FileOutcome outcome) => Results.Count(r => r.Outcome == outcome);
}

/// <summary>
/// 批处理流水线调度器：把每个文件复制到输出目录，然后依次执行各步骤。
/// 所有结果都通过返回值交代，不向界面抛异常（开始前的守卫除外）。
/// </summary>
public sealed class BatchPipelineExecutor
{
    /// <summary>
    /// 开始前的沙盒守卫：输出目录不能是源文件所在目录或它的上级目录，否则副本就是原文件。
    /// 返回 null 表示没有问题。
    /// </summary>
    public static string? Validate(IReadOnlyList<BatchInput> inputs, string outputRootDir)
    {
        return PathIdentity.ValidateOutputIsolation(outputRootDir, inputs.Select(i => i.SourcePath));
    }

    /// <remarks>
    /// 约定：某一步失败时，该文件后面的步骤不再执行，已产生的中间文件保留在输出目录里，结果状态是 Failed。
    /// 被跳过（Skipped）和成功是两种状态。
    /// </remarks>
    public async Task<BatchSummary> ExecuteBatchAsync(
        IReadOnlyList<BatchInput> inputs,
        IReadOnlyList<PipelineStep> steps,
        string outputRootDir,
        IProgress<BatchProgress>? progress,
        CancellationToken token)
    {
        var results = new List<FileBatchResult>(inputs.Count);
        if (inputs.Count == 0) return new BatchSummary(results, false);

        // 界面会提前调用 Validate 给出友好提示；这里是最后一道保险
        if (Validate(inputs, outputRootDir) is { } problem) throw new InvalidOperationException(problem);

        var outputRoot = Path.GetFullPath(outputRootDir);
        Directory.CreateDirectory(outputRoot);

        for (var i = 0; i < inputs.Count; i++)
        {
            var input = inputs[i];
            FileBatchResult result;
            if (token.IsCancellationRequested)
            {
                result = new FileBatchResult(input, FileOutcome.Cancelled, "已取消，未处理", null);
            }
            else
            {
                // 文件复制前再查一次物理路径：防止批次开始后输出目录被换成指向源目录的 Junction。
                var liveProblem = PathIdentity.ValidateOutputIsolation(outputRoot, [input.SourcePath]);
                result = liveProblem is not null
                    ? new FileBatchResult(input, FileOutcome.Failed, "输出目录安全校验失败：" + liveProblem, null)
                    : await ProcessOneAsync(input, steps, outputRoot, token).ConfigureAwait(false);
            }
            results.Add(result);
            progress?.Report(new BatchProgress(i + 1, inputs.Count, result));
        }
        return new BatchSummary(results, token.IsCancellationRequested);
    }

    private static async Task<FileBatchResult> ProcessOneAsync(
        BatchInput input,
        IReadOnlyList<PipelineStep> steps,
        string outputRoot,
        CancellationToken token)
    {
        string? workingPath = null;
        FileContext? context = null;
        try
        {
            var requestedPath = Path.GetFullPath(Path.Combine(outputRoot, input.RelativePath));
            if (!PathIdentity.IsSameOrInside(requestedPath, outputRoot))
                return new FileBatchResult(input, FileOutcome.Failed, "输出路径超出输出目录，已拒绝写入", null);
            workingPath = PathNormalizer.UniquePath(requestedPath);
            Directory.CreateDirectory(Path.GetDirectoryName(workingPath)!);
            File.Copy(input.SourcePath, workingPath, overwrite: false);     // 唯一路径，不会覆盖已有结果/手工文件
            // 复制前已经校验过一次；复制后再核对实际输出根，若竞态期间被换成源目录/上级，
            // 清理刚创建的文件并失败，避免把产物留在源目录里。
            var postCopyProblem = PathIdentity.ValidateOutputIsolation(outputRoot, [input.SourcePath]);
            if (postCopyProblem is not null)
            {
                TryDelete(workingPath);
                return new FileBatchResult(input, FileOutcome.Failed, "输出目录安全校验失败：" + postCopyProblem, null);
            }
            // File.Copy 会保留源文件的只读属性；工作副本必须可写，否则后续处理器保存会失败。
            var workingAttributes = File.GetAttributes(workingPath);
            if ((workingAttributes & FileAttributes.ReadOnly) != 0)
                File.SetAttributes(workingPath, workingAttributes & ~FileAttributes.ReadOnly);

            context = new FileContext
            {
                OriginalPath = input.SourcePath,
                WorkingPath = workingPath,
                OutputDirectory = Path.GetDirectoryName(workingPath)!,
            };

            var done = 0;
            var skipped = 0;
            foreach (var step in steps)
            {
                if (token.IsCancellationRequested) break;

                var extension = Path.GetExtension(context.WorkingPath).ToLowerInvariant();
                if (!step.Processor.SupportedExtensions.Contains(extension))      // 例：上一步已转成 PDF，本步只认 Word
                {
                    skipped++;
                    continue;
                }

                var result = await step.Processor.ExecuteAsync(step.Options, context, token).ConfigureAwait(false);
                if (!result.IsSuccess)
                {
                    return new FileBatchResult(input, FileOutcome.Failed, $"「{step.Processor.Name}」失败：{result.Message}", context.WorkingPath);
                }

                if (result.IsSkipped)
                {
                    skipped++;
                    continue;
                }

                done++;
                if (!string.IsNullOrEmpty(result.OutputFilePath) && File.Exists(result.OutputFilePath))
                {
                    context.WorkingPath = result.OutputFilePath;                  // 上一步的产物交给下一步
                    workingPath = context.WorkingPath;
                }
            }

            if (token.IsCancellationRequested)
                return new FileBatchResult(input, FileOutcome.Cancelled, "已取消", context.WorkingPath);

            if (done == 0)
                return new FileBatchResult(input, FileOutcome.Skipped, "没有适用于该文件的步骤", context.WorkingPath);

            var note = skipped > 0 ? $"，跳过 {skipped} 步" : string.Empty;
            return new FileBatchResult(input, FileOutcome.Success, $"完成 {done} 步{note}", context.WorkingPath);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            Log.Warning(ex, "处理文件异常：{File}", input.SourcePath);
            var reason = ex is IOException ? "文件无法读取或被占用" : ex.Message;
            return new FileBatchResult(input, FileOutcome.Failed, reason, context?.WorkingPath ?? workingPath);
        }
        catch (OperationCanceledException)
        {
            return new FileBatchResult(input, FileOutcome.Cancelled, "已取消", context?.WorkingPath ?? workingPath);
        }
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch (Exception)
        {
            // 清理失败不掩盖安全校验失败本身
        }
    }
}
