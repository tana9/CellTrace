using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellTrace.Application.Viewer;
using CellTrace.Domain.Workbooks;
using TypeGen.Core;
using TypeGen.Core.Converters;
using TypeGen.Core.Generator;
using TypeGen.Core.SpecGeneration;

return WorkbookContractGenerator.Run(args);

internal static class WorkbookContractGenerator
{
    public static int Run(string[] args)
    {
        if (args.Length is < 1 or > 2 || (args.Length == 2 && args[1] != "--check"))
        {
            Console.Error.WriteLine("Usage: CellTrace.TypeGen <output-directory> [--check]");
            return 2;
        }

        var output = Path.GetFullPath(args[0]);
        var declarations = Generate();
        if (ReportUnexpected(output, declarations))
        {
            return 1;
        }

        if (args.Length == 1)
        {
            Write(output, declarations);
            return 0;
        }

        return Check(output, declarations) ? 0 : 1;
    }

    /// <summary>Reports declaration files that nothing generates any more; returns whether there were any.</summary>
    private static bool ReportUnexpected(string output, Dictionary<string, string> declarations)
    {
        var existing = Directory.Exists(output) ? Directory.GetFiles(output, "*.d.ts") : [];
        var unexpected = existing.Where(file => !declarations.ContainsKey(Path.GetFileName(file))).ToArray();
        foreach (var file in unexpected)
        {
            Console.Error.WriteLine($"Unexpected declaration: {file}");
        }

        return unexpected.Length > 0;
    }

    private static void Write(string output, Dictionary<string, string> declarations)
    {
        Directory.CreateDirectory(output);
        foreach (var (name, content) in declarations)
        {
            File.WriteAllText(Path.Combine(output, name), content);
        }
    }

    /// <summary>Whether every declaration on disk matches what would be generated; reports each one that does not.</summary>
    private static bool Check(string output, Dictionary<string, string> declarations)
    {
        var upToDate = true;
        foreach (var (name, content) in declarations)
        {
            var file = Path.Combine(output, name);
            if (!File.Exists(file) || File.ReadAllText(file).ReplaceLineEndings("\n") != content)
            {
                Console.Error.WriteLine($"Stale or missing declaration: {name}. Run task web:types.");
                upToDate = false;
            }
        }

        return upToDate;
    }

    private static Dictionary<string, string> Generate()
    {
        var options = new GeneratorOptions
        {
            ExportTypesAsInterfacesByDefault = true,
            TypeScriptFileExtension = "d.ts",
            UseImportType = true,
            EnumStringInitializers = true,
            SingleQuotes = true,
            TabLength = 2,
            CsNullableTranslation = StrictNullTypeUnionFlags.Optional
        };
        options.EnumStringInitializersConverters.Add(new WireEnumNames());
        var generator = new Generator(options);
        var declarations = new Dictionary<string, string>(StringComparer.Ordinal);
        generator.UnsubscribeDefaultFileContentGeneratedHandler();
        generator.FileContentGenerated += (_, file) =>
            declarations.Add(Path.GetFileName(file.FilePath), file.FileContent.ReplaceLineEndings("\n").TrimEnd() + "\n");
        generator.Generate(new WorkbookSpec());
        declarations.Add("viewer-commands.d.ts", GenerateCommands());
        return declarations.Count > 0 ? declarations : throw new InvalidOperationException("No declarations were generated.");
    }

    private static string GenerateCommands()
    {
        // The command IDs are inlined by tsc, so the offline report needs no additional script.
        var commands = typeof(ViewerCommands).GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.IsLiteral && field.FieldType == typeof(string))
            .OrderBy(field => field.Name, StringComparer.Ordinal)
            .Select(field => $"  {field.Name} = {JsonSerializer.Serialize(field.GetRawConstantValue())},");
        return "// Generated from ViewerCommands in C#. Do not edit.\n"
            + "declare const enum ViewerCommand {\n" + string.Join('\n', commands) + "\n}\n";
    }

    private sealed class WorkbookSpec : GenerationSpec
    {
        public override void OnBeforeGeneration(OnBeforeGenerationArgs args)
        {
            AddInterface<WorkbookTransferHeader>();
            AddInterface<InteractiveReportPayload>();
            AddInterface<FormulaReviewResponse>();

            // Nullable members are already optional. Honor explicit omissions of non-null defaults too.
            var operand = AddInterface<FormulaOperand>();
            foreach (var property in typeof(FormulaOperand).GetProperties())
            {
                if (property.GetCustomAttribute<JsonIgnoreAttribute>()?.Condition == JsonIgnoreCondition.WhenWritingDefault)
                    operand.Member(property.Name).Optional();
            }
        }
    }

    private sealed class WireEnumNames : IMemberNameConverter
    {
        private static readonly JsonSerializerOptions s_json = new(JsonSerializerDefaults.Web);

        public string Convert(string name, MemberInfo memberInfo) =>
            memberInfo is FieldInfo field
                ? JsonSerializer.SerializeToElement(field.GetValue(null), field.FieldType, s_json).GetString() ?? name
                : name;
    }
}
