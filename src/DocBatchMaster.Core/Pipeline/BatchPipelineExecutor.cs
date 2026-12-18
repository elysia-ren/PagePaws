using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using Microsoft.Win32.SafeHandles;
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

        var cancelled = false;
        var outputRoot = Path.GetFullPath(outputRootDir);
        Directory.CreateDirectory(outputRoot);
        if (!PathIdentity.TryResolveExisting(outputRoot, out var expectedOutput, out var rootError))
            throw new InvalidOperationException("无法确认输出目录的真实位置：" + rootError);

        var degree = DetermineParallelism(steps, inputs.Count);
        if (degree > 1)
            return await ExecuteParallelAsync(inputs, steps, outputRoot, expectedOutput, degree, progress, token).ConfigureAwait(false);

        for (var i = 0; i < inputs.Count; i++)
        {
            var input = inputs[i];
            FileBatchResult result;
            if (token.IsCancellationRequested)
            {
                cancelled = true;
                result = new FileBatchResult(input, FileOutcome.Cancelled, "已取消，未处理", null);
            }
            else
            {
                // 文件复制前再查一次物理路径：防止批次开始后输出目录被换成指向源目录的 Junction。
                var liveProblem = PathIdentity.ValidateOutputIsolation(outputRoot, [input.SourcePath]);
                result = liveProblem is not null
                    ? new FileBatchResult(input, FileOutcome.Failed, "输出目录安全校验失败：" + liveProblem, null)
                    : await ProcessOneAsync(input, steps, outputRoot, expectedOutput, token).ConfigureAwait(false);
            }
            results.Add(result);
            if (result.Outcome == FileOutcome.Cancelled) cancelled = true;
            progress?.Report(new BatchProgress(i + 1, inputs.Count, result));
        }
        return new BatchSummary(results, cancelled);
    }

    /// <summary>
    /// 自动决定同时处理几个文件：只有所有处理器都声明了并行度（例如都路由到多通道文档引擎宿主）时才并行，
    /// 取各步骤声明值的最小值；任何步骤不支持并行（没有实现 IFileParallelism）都退回串行，保持未知处理器的安全。
    /// </summary>
    private static int DetermineParallelism(IReadOnlyList<PipelineStep> steps, int fileCount)
    {
        if (steps.Count == 0 || fileCount <= 1) return 1;
        var degree = int.MaxValue;
        foreach (var step in steps)
        {
            if (step.Processor is not IFileParallelism parallelism) return 1;
            degree = Math.Min(degree, Math.Max(1, parallelism.ParallelFileCount));
        }
        return Math.Min(degree == int.MaxValue ? 1 : degree, fileCount);
    }

    private async Task<BatchSummary> ExecuteParallelAsync(
        IReadOnlyList<BatchInput> inputs,
        IReadOnlyList<PipelineStep> steps,
        string outputRoot,
        ResolvedPath expectedOutput,
        int degree,
        IProgress<BatchProgress>? progress,
        CancellationToken token)
    {
        var results = new FileBatchResult?[inputs.Count];
        var cancelled = 0;
        var completed = 0;
        var next = -1;

        async Task WorkerAsync()
        {
            while (true)
            {
                var i = Interlocked.Increment(ref next);
                if (i >= inputs.Count) return;
                var input = inputs[i];
                FileBatchResult result;
                if (token.IsCancellationRequested)
                {
                    Interlocked.Exchange(ref cancelled, 1);
                    result = new FileBatchResult(input, FileOutcome.Cancelled, "已取消，未处理", null);
                }
                else
                {
                    // 与串行路径相同的输出根隔离检查；每个文件仍然先复制到工作副本再处理。
                    var liveProblem = PathIdentity.ValidateOutputIsolation(outputRoot, [input.SourcePath]);
                    result = liveProblem is not null
                        ? new FileBatchResult(input, FileOutcome.Failed, "输出目录安全校验失败：" + liveProblem, null)
                        : await ProcessOneAsync(input, steps, outputRoot, expectedOutput, token).ConfigureAwait(false);
                }
                results[i] = result;
                if (result.Outcome == FileOutcome.Cancelled) Interlocked.Exchange(ref cancelled, 1);
                var done = Interlocked.Increment(ref completed);
                progress?.Report(new BatchProgress(done, inputs.Count, result));
            }
        }

        var workers = Enumerable.Range(0, degree).Select(_ => Task.Run(WorkerAsync)).ToArray();
        await Task.WhenAll(workers).ConfigureAwait(false);
        var ordered = new List<FileBatchResult>(inputs.Count);
        for (var i = 0; i < inputs.Count; i++)
            ordered.Add(results[i] ?? new FileBatchResult(inputs[i], FileOutcome.Failed, "内部错误：没有结果", null));
        return new BatchSummary(ordered, cancelled != 0);
    }

    private static async Task<FileBatchResult> ProcessOneAsync(
        BatchInput input,
        IReadOnlyList<PipelineStep> steps,
        string outputRoot,
        ResolvedPath expectedOutput,
        CancellationToken token)
    {
        string? workingPath = null;
        FileContext? context = null;
        SafeFileHandle? workingHandle = null;
        string workingError = string.Empty;
        var createdPath = false;
        var handedOff = false;
        try
        {
            var requestedPath = Path.GetFullPath(Path.Combine(outputRoot, input.RelativePath));
            if (!PathIdentity.IsSameOrInside(requestedPath, outputRoot))
                return new FileBatchResult(input, FileOutcome.Failed, "输出路径超出输出目录，已拒绝写入", null);
            // 通过句柄创建并写入工作副本：创建之后即使输出目录被换成指向源目录的 Junction，
            // 后续清理按句柄标记删除，只会删掉这个刚创建的文件，不会误删原件。
            var created = CreateWorkingCopy(input.SourcePath, requestedPath, out workingPath, out workingHandle, out workingError);
            createdPath = created;
            if (!created)
                return new FileBatchResult(input, FileOutcome.Failed, workingError, null);
            // 在把文件交给处理器之前，用尚未释放的句柄解析真实物理位置：
            // 输出目录内部若有指向外部的 Junction，字符串路径检查会通过，但文件实际落在输出根之外。
            if (!PathIdentity.TryResolveHandle(workingHandle!, workingPath!, out var workingResolved, out var handleError)
                || !PathIdentity.IsSameOrInside(workingResolved.PhysicalPath, expectedOutput.PhysicalPath))
            {
                TryDeleteCreated(ref workingHandle, workingPath);
                return new FileBatchResult(input, FileOutcome.Failed,
                    "工作副本实际不在输出目录内（路径可能经过链接/重定向），已拒绝处理："
                    + (string.IsNullOrEmpty(handleError) ? workingResolved?.PhysicalPath : handleError),
                    null);
            }
            // 复制前已经校验过一次；复制后再核对实际输出根，若竞态期间被换成源目录/上级，
            // 通过创建的句柄清理刚创建的副本并失败，避免把产物留在源目录里或误删源文件。
            var postCopyProblem = PathIdentity.ValidateOutputIsolation(outputRoot, [input.SourcePath]);
            if (postCopyProblem is not null)
            {
                TryDeleteCreated(ref workingHandle, workingPath!);
                return new FileBatchResult(input, FileOutcome.Failed, "输出目录安全校验失败：" + postCopyProblem, null);
            }
            if (OutputRootChanged(outputRoot, expectedOutput))
            {
                TryDeleteCreated(ref workingHandle, workingPath!);
                return new FileBatchResult(input, FileOutcome.Failed, "输出目录在批次中被切换，已停止处理该文件", null);
            }
            // 新创建的文件天然可写（不继承源文件的只读属性），工作副本可直接交给处理器。
            workingHandle?.Dispose();
            workingHandle = null;
            handedOff = true;

            context = new FileContext
            {
                OriginalPath = input.SourcePath,
                WorkingPath = workingPath!,
                OutputDirectory = Path.GetDirectoryName(workingPath!)!,
            };

            var done = 0;
            var skipped = 0;
            foreach (var step in steps)
            {
                if (token.IsCancellationRequested) break;
                if (OutputRootChanged(outputRoot, expectedOutput))
                    return new FileBatchResult(input, FileOutcome.Failed, "输出目录在批次中被切换，已停止处理该文件", context.WorkingPath);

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
                    if (OutputRootChanged(outputRoot, expectedOutput))
                        return new FileBatchResult(input, FileOutcome.Failed, "输出目录在批次中被切换，已停止处理该文件", context.WorkingPath);
                    // 产物可能落在输出目录内部的 Junction 后面：按真实物理路径复核，绝不让后续步骤写穿到输出根之外。
                    if (!IsPhysicallyInside(result.OutputFilePath, expectedOutput.PhysicalPath))
                        return new FileBatchResult(input, FileOutcome.Failed,
                            "上一步的产物不在输出目录内（可能经过链接/重定向），已停止处理该文件",
                            context.WorkingPath);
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
            var reason = ex is IOException
                ? "处理文件时发生 I/O 错误（文件被占用、路径过长或磁盘空间不足）：" + ex.Message
                : ex.Message;
            return new FileBatchResult(input, FileOutcome.Failed, reason, context?.WorkingPath ?? workingPath);
        }
        catch (OperationCanceledException ex)
        {
            if (token.IsCancellationRequested)
                return new FileBatchResult(input, FileOutcome.Cancelled, "已取消", context?.WorkingPath ?? workingPath);
            // 令牌没有取消，说明是处理器内部的中断，不能当作用户取消，也不能继续“成功”语义。
            return new FileBatchResult(input, FileOutcome.Failed,
                "处理被中断（批次未取消）：" + ex.Message, context?.WorkingPath ?? workingPath);
        }
        finally
        {
            if (!handedOff && createdPath)
                TryDeleteCreated(ref workingHandle, workingPath);
            workingHandle?.Dispose();
        }
    }

    private static bool OutputRootChanged(string outputRoot, ResolvedPath expected)
    {
        if (!PathIdentity.TryResolveExisting(outputRoot, out var current, out _)) return true;
        if (!string.Equals(current.PhysicalPath, expected.PhysicalPath, StringComparison.OrdinalIgnoreCase)) return true;
        if (expected.Identity is { } expectedId && current.Identity is { } currentId && expectedId != currentId) return true;
        return false;
    }

    private static bool IsPhysicallyInside(string path, string expectedRootPhysicalPath)
    {
        if (!PathIdentity.TryResolveExisting(path, out var resolved, out _)) return false;
        return PathIdentity.IsSameOrInside(resolved.PhysicalPath, expectedRootPhysicalPath);
    }

    /// <summary>
    /// 把源文件复制成输出目录下的新副本。返回 false 时 error 是给用户的原因。
    /// 只创建新文件（CreateNew），不覆盖已有文件。
    /// </summary>
    private static bool CreateWorkingCopy(string sourcePath, string requestedPath, out string? workingPath, out SafeFileHandle? handle, out string error)
    {
        workingPath = null;
        handle = null;
        error = string.Empty;
        try
        {
            using var source = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            Directory.CreateDirectory(Path.GetDirectoryName(requestedPath)!);
            var candidate = PathNormalizer.UniquePath(requestedPath);
            for (var attempt = 0; attempt < 8; attempt++)
            {
                var created = PathIdentity.CreateNewFileForWrite(candidate, out var code, out _);
                if (created is not null)
                {
                    try
                    {
                        PathIdentity.CopyStreamToHandle(source, created);
                        workingPath = candidate;
                        handle = created;
                        return true;
                    }
                    catch
                    {
                        TryDeleteCreated(ref created, candidate);
                        throw;
                    }
                }
                if (code is not (PathIdentity.ErrorFileExists or PathIdentity.ErrorAlreadyExists))
                {
                    error = "无法创建输出副本（位置不可写或输出路径异常）：" + new System.ComponentModel.Win32Exception(code).Message + $"（Win32 错误 {code}）";
                    return false;
                }
                // 另一个进程刚好抢先创建了这个名字：换下一个唯一名字，绝不覆盖。
                candidate = NextCandidate(candidate);
            }
            error = "无法为输出副本找到不冲突的文件名";
            return false;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            error = "无法读取源文件或写入输出副本（文件可能被占用、只读或磁盘空间不足）：" + ex.Message;
            return false;
        }
    }

    private static string NextCandidate(string path)
    {
        var directory = Path.GetDirectoryName(path)!;
        var stem = Path.GetFileNameWithoutExtension(path);
        var extension = Path.GetExtension(path);
        for (var n = 2; ; n++)
        {
            var candidate = Path.Combine(directory, $"{stem}_{n}{extension}");
            if (!File.Exists(candidate)) return candidate;
        }
    }

    /// <summary>通过创建时得到的句柄把新副本标记为关闭即删除；无法确认时宁可保留副本，也不按路径去删可能已被重定向的文件。</summary>
    private static void TryDeleteCreated(ref SafeFileHandle? handle, string? path)
    {
        if (handle is not null)
        {
            try
            {
                if (!PathIdentity.TryMarkForDeletion(handle))
                    Log.Warning("无法标记清理输出副本（将保留该文件）：{File}", path);
            }
            catch (Exception ex)
            {
                Log.Warning(ex, "标记清理输出副本失败（将保留该文件）：{File}", path);
            }
            finally
            {
                handle.Dispose();
                handle = null;
            }
        }
    }
}
