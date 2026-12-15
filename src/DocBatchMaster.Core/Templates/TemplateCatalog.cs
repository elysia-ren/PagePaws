using DocBatchMaster.Core.Interfaces;

namespace DocBatchMaster.Core.Templates;

/// <summary>
/// 参数模板的覆盖校验。界面按处理器的参数类型找 DataTemplate；
/// 这里只做纯逻辑判断，方便在没有 WPF 的单测里验证"漏配模板要留下警告"。
/// </summary>
public static class TemplateCatalog
{
    public static IReadOnlyList<Type> FindMissingTemplates(
        IEnumerable<IFileProcessor> processors,
        IEnumerable<Type> templateDataTypes)
    {
        var available = new HashSet<Type>(templateDataTypes);
        return processors
            .Where(p => !available.Contains(p.OptionsType))
            .Select(p => p.OptionsType)
            .Distinct()
            .ToList();
    }

    public static void Validate(
        IEnumerable<IFileProcessor> processors,
        IEnumerable<Type> templateDataTypes,
        Action<string> warn)
    {
        var available = new HashSet<Type>(templateDataTypes);
        foreach (var processor in processors)
        {
            if (available.Contains(processor.OptionsType)) continue;
            warn($"处理器 {processor.Id} 的参数类型 {processor.OptionsType.Name} 没有配置模板，界面上只会显示类型名");
        }
    }
}
