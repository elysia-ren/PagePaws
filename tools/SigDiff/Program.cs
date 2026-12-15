using System.Collections.Immutable;
using System.Reflection;
using System.Reflection.Metadata;
using System.Reflection.Metadata.Ecma335;
using System.Reflection.PortableExecutable;
using System.Text;

// Usage: SigDiff <microsoft interop dll> <wps interop dll>
// Reads metadata only (never loads or executes the assemblies) and compares interface member signatures and enum values.
Console.OutputEncoding = Encoding.UTF8;
if (args.Length < 2) { Console.Error.WriteLine("usage: SigDiff <ms.dll> <wps.dll> [interface-to-dump]"); return 2; }

var ms = Model.Load(args[0]);
var wps = Model.Load(args[1]);
Console.WriteLine($"MS : {ms.TypeCount} types, {ms.InterfaceCount} interfaces, {ms.Enums.Count} enums");
Console.WriteLine($"WPS: {wps.TypeCount} types, {wps.InterfaceCount} interfaces, {wps.Enums.Count} enums");

// ---- interface member signatures ----
var interesting = new HashSet<string>(StringComparer.Ordinal)
{
    "Word._Application", "Word.Documents", "Word._Document", "Word.Range", "Word.Find", "Word.Replacement", "Word.StoryRanges", "Word.Shapes", "Word.Shape", "Word.GroupShapes",
    "Word.TextFrame", "Word.Sections", "Word.Section", "Word.HeadersFooters", "Word.HeaderFooter", "Word.InlineShapes", "Word.InlineShape", "Word.Window", "Word.Tables", "Word.Table",
    "Word._Font", "Word._ParagraphFormat", "Word.Paragraphs", "Word.Paragraph", "Word.PageSetup", "Word.ShapesRange", "Word._Global", "Word.Borders", "Word.Row", "Word.Rows", "Word.Column", "Word.Cells", "Word.Cell",
};
var diffs = new List<(string Iface, string Member, string Ms, string Wps)>();
int commonInterfaces = 0, sameMembers = 0;
foreach (var (iface, msMembers) in ms.Interfaces)
{
    if (!wps.Interfaces.TryGetValue(iface, out var wpsMembers)) continue;
    commonInterfaces++;
    var keys = new SortedSet<string>(msMembers.Keys, StringComparer.Ordinal);
    keys.UnionWith(wpsMembers.Keys);
    foreach (var key in keys)
    {
        var a = msMembers.TryGetValue(key, out var x) ? Helper.Norm(x) : null;
        var b = wpsMembers.TryGetValue(key, out var y) ? Helper.Norm(y) : null;
        if (a == b) sameMembers++;
        else diffs.Add((iface, key, a ?? "(missing in MS)", b ?? "(missing in WPS)"));
    }
}
Console.WriteLine();
Console.WriteLine($"Interfaces present in both: {commonInterfaces}; identical members: {sameMembers}; differing members: {diffs.Count}");
Console.WriteLine("  of which only on one side (name not in the other): " + diffs.Count(d => d.Ms.StartsWith("(missing") || d.Wps.StartsWith("(missing")));
Console.WriteLine("  both sides have the member but the signature differs: " + diffs.Count(d => !d.Ms.StartsWith("(missing") && !d.Wps.StartsWith("(missing")));

Console.WriteLine();
Console.WriteLine("=== Interfaces we rely on: every differing member ===");
foreach (var iface in interesting.OrderBy(i => i, StringComparer.Ordinal))
{
    var rows = diffs.Where(d => d.Iface == iface).ToList();
    var inMs = ms.Interfaces.TryGetValue(iface, out var m) ? m.Count : 0;
    Console.WriteLine($"-- {iface}: {rows.Count} differing, {inMs} members in MS");
    foreach (var d in rows) Console.WriteLine($"   {d.Member,-34} MS: {d.Ms,-46} WPS: {d.Wps}");
}

Console.WriteLine();
Console.WriteLine("=== Interfaces with the most differences (top 15) ===");
foreach (var g in diffs.GroupBy(d => d.Iface).OrderByDescending(g => g.Count()).Take(15))
    Console.WriteLine($"   {g.Key,-28} {g.Count()}");

// ---- vtable order check ----
int orderOk = 0, orderInterleaved = 0, orderBroken = 0; var interleaved = new List<string>(); var broken = new List<string>();
foreach (var (iface, msOrder) in ms.Order)
{
    if (!wps.Order.TryGetValue(iface, out var wpsOrder)) continue;
    int cursor = 0; bool isBroken = false; int extrasBeforeEnd = 0;
    foreach (var key in wpsOrder)
    {
        int at = msOrder.FindIndex(start => start == key);
        if (at < 0) { if (cursor < msOrder.Count) extrasBeforeEnd++; continue; }
        if (at < cursor) isBroken = true; else cursor = at + 1;
    }
    if (isBroken || cursor < msOrder.Count) { orderBroken++; broken.Add(iface); }
    else if (extrasBeforeEnd > 0) { orderInterleaved++; interleaved.Add($"{iface} (+{extrasBeforeEnd} inside)"); }
    else orderOk++;
}
Console.WriteLine($"Vtable order: MS sequence is a prefix of WPS: {orderOk}; WPS extras inserted before the end: {orderInterleaved}; relative order differs: {orderBroken}");
foreach (var line in interleaved.Take(40)) Console.WriteLine("   interleaved: " + line);
foreach (var line in broken.Take(40)) Console.WriteLine("   broken: " + line);
Console.WriteLine("--- MS-only members (missing in WPS) ---");
foreach (var d in diffs.Where(d => d.Wps.StartsWith("(missing"))) Console.WriteLine($"   {d.Iface}.{d.Member}  {Helper.Norm(d.Ms)}");
// ---- dump requested interface members ----
if (args.Length == 3) { Dump(ms, args[2], "MS "); Dump(wps, args[2], "WPS"); return 0; }
static void Dump(Model model, string iface, string tag) { if (!model.Interfaces.TryGetValue(iface, out var members)) { Console.WriteLine(tag + iface + ": (interface missing)"); return; } foreach (var kv in members.OrderBy(k => k.Key, StringComparer.Ordinal)) Console.WriteLine(tag + kv.Key.PadRight(36) + Helper.Norm(kv.Value)); }
// ---- enums ----
Console.WriteLine();
Console.WriteLine("=== Enums ===");
int enumCommon = 0, enumSame = 0; var enumDiffs = new List<string>();
foreach (var (name, msValues) in ms.Enums)
{
    if (!wps.Enums.TryGetValue(name, out var wpsValues)) continue;
    enumCommon++;
    var keys = new SortedSet<string>(msValues.Keys, StringComparer.Ordinal); keys.UnionWith(wpsValues.Keys);
    var allSame = true;
    foreach (var k in keys)
    {
        var a = msValues.TryGetValue(k, out var x) ? x : (long?)null;
        var b = wpsValues.TryGetValue(k, out var y) ? y : (long?)null;
        if (a == b) continue;
        allSame = false; enumDiffs.Add($"{name}.{k}: MS={(a?.ToString() ?? "missing")} WPS={(b?.ToString() ?? "missing")}");
    }
    if (allSame) enumSame++;
}
Console.WriteLine($"Enums present in both: {enumCommon}; identical: {enumSame}; with differences: {enumDiffs.Count} member(s)");
foreach (var line in enumDiffs.Take(60)) Console.WriteLine("   " + line);

foreach (var e in new[] { "Word.WdFindWrap", "Word.WdStoryType" })
{
    Console.WriteLine($"-- {e} in WPS: " + (wps.Enums.TryGetValue(e, out var w) ? string.Join(", ", w.Select(kv => $"{kv.Key}={kv.Value}")) : "(missing)"));
    Console.WriteLine($"-- {e} in MS : " + (ms.Enums.TryGetValue(e, out var m2) ? string.Join(", ", m2.Select(kv => $"{kv.Key}={kv.Value}")) : "(missing)"));
}
return 0;

static class Helper
{
    // Microsoft's namespaces are normalised to the short names WPS uses, so the same type has the same key on both sides.
    public static string Norm(string s) => s
        .Replace("Microsoft.Office.Interop.Word.", "Word.")
        .Replace("Microsoft.Office.Core.", "Office.")
        .Replace("Microsoft.Vbe.Interop.", "VBIDE.");
}

sealed class Provider : ISignatureTypeProvider<string, EntityHandle>
{
    public string DefName(MetadataReader r, TypeDefinitionHandle h)
    {
        var td = r.GetTypeDefinition(h);
        var name = r.GetString(td.Name);
        var declaring = td.GetDeclaringType();
        if (!declaring.IsNil) return DefName(r, declaring) + "+" + name;
        return td.Namespace.IsNil ? name : r.GetString(td.Namespace) + "." + name;
    }
    public string RefName(MetadataReader r, TypeReferenceHandle h)
    {
        var tr = r.GetTypeReference(h);
        var name = r.GetString(tr.Name);
        if (tr.ResolutionScope.Kind == HandleKind.TypeReference) return RefName(r, (TypeReferenceHandle)tr.ResolutionScope) + "+" + name;
        return tr.Namespace.IsNil ? name : r.GetString(tr.Namespace) + "." + name;
    }
    public string GetTypeFromDefinition(MetadataReader reader, TypeDefinitionHandle handle, byte rawTypeKind) => DefName(reader, handle);
    public string GetTypeFromReference(MetadataReader reader, TypeReferenceHandle handle, byte rawTypeKind) => RefName(reader, handle);
    public string GetTypeFromSpecification(MetadataReader reader, EntityHandle genericContext, TypeSpecificationHandle handle, byte rawTypeKind)
        => reader.GetTypeSpecification(handle).DecodeSignature(this, genericContext);
    public string GetPrimitiveType(PrimitiveTypeCode typeCode) => typeCode.ToString();
    public string GetSZArrayType(string elementType) => elementType + "[]";
    public string GetArrayType(string elementType, ArrayShape shape) => elementType + "[*]";
    public string GetByReferenceType(string elementType) => "ref " + elementType;
    public string GetPointerType(string elementType) => elementType + "*";
    public string GetGenericInstantiation(string genericType, ImmutableArray<string> typeArguments) => genericType + "<" + string.Join(",", typeArguments) + ">";
    public string GetGenericArgument(string type) => type;
    public string GetGenericTypeParameter(EntityHandle genericContext, int index) => "!" + index;
    public string GetGenericMethodParameter(EntityHandle genericContext, int index) => "!!" + index;
    public string GetModifiedType(string? modifier, string unmodifiedType, bool isRequired) => unmodifiedType;
    public string GetPinnedType(string elementType) => elementType;
    public string GetFunctionPointerType(MethodSignature<string> signature) => "fnptr";
    public bool IsNullableType(string type) => false;
}

sealed class Model
{
    public Dictionary<string, Dictionary<string, string>> Interfaces = new(StringComparer.Ordinal);
    public Dictionary<string, Dictionary<string, long>> Enums = new(StringComparer.Ordinal);
    public Dictionary<string, List<string>> Order = new(StringComparer.Ordinal);   // member keys in metadata (= vtable) order
    public int TypeCount, InterfaceCount;

    public static Model Load(string path)
    {
        using var stream = File.OpenRead(path);
        using var pe = new PEReader(stream);
        var reader = pe.GetMetadataReader();
        var model = new Model();
        var provider = new Provider();

        foreach (var tdh in reader.TypeDefinitions)
        {
            var td = reader.GetTypeDefinition(tdh);
            model.TypeCount++;
            var name = Helper.Norm(provider.DefName(reader, tdh));

            if ((td.Attributes & TypeAttributes.ClassSemanticsMask) == TypeAttributes.Interface)
            {
                model.InterfaceCount++;
                var members = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (var mh in td.GetMethods())
                {
                    var m = reader.GetMethodDefinition(mh);
                    string key, sig;
                    try
                    {
                        var s = m.DecodeSignature(provider, default);
                        key = reader.GetString(m.Name) + "/" + s.ParameterTypes.Length;
                        sig = $"{reader.GetString(m.Name)}({string.Join(", ", s.ParameterTypes)}): {s.ReturnType}";
                    }
                    catch (Exception ex) { key = reader.GetString(m.Name) + "/?"; sig = "<decode error: " + ex.Message + ">"; }
                    members[key] = sig;
                }
                model.Interfaces[name] = members;
                model.Order[name] = members.Keys.ToList();
            }
            else if (td.BaseType.Kind == HandleKind.TypeReference && provider.RefName(reader, (TypeReferenceHandle)td.BaseType) == "System.Enum")
            {
                var values = new Dictionary<string, long>(StringComparer.Ordinal);
                foreach (var fh in td.GetFields())
                {
                    var constantHandle = reader.GetFieldDefinition(fh).GetDefaultValue();
                    if (constantHandle.IsNil) continue;
                    var constant = reader.GetConstant(constantHandle);
                    var blob = reader.GetBlobReader(constant.Value);
                    var value = constant.TypeCode switch
                    {
                        ConstantTypeCode.Int32 => blob.ReadInt32(),
                        ConstantTypeCode.UInt32 => blob.ReadUInt32(),
                        ConstantTypeCode.Int16 => blob.ReadInt16(),
                        ConstantTypeCode.UInt16 => blob.ReadUInt16(),
                        ConstantTypeCode.SByte => blob.ReadSByte(),
                        ConstantTypeCode.Byte => blob.ReadByte(),
                        _ => long.MinValue,
                    };
                    values[reader.GetString(reader.GetFieldDefinition(fh).Name)] = value;
                }
                model.Enums[name] = values;
            }
        }
        return model;
    }
}
