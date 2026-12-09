using CellTrace.Domain.Workbooks;
using Mono.Cecil;
using NUnit.Framework;

namespace CellTrace.Tests.Architecture;

public sealed class LayerDependencyTests
{
    private static readonly string[] Layers = ["Domain", "Application", "Infrastructure", "Presentation"];
    private static readonly string[] OutsideLayers = ["ClosedXML", "DocumentFormat.OpenXml", "System.Windows", "Microsoft.Web.WebView2", "CommunityToolkit", "Microsoft.Win32"];
    private const string ViewModelNamespace = "CellTrace.Presentation.ViewModels";
    private static readonly string[] ViewModelForbidden = ["System.Windows", "Microsoft.Web.WebView2", "Microsoft.Win32", "Microsoft.Xaml.Behaviors",
        "CellTrace.Presentation.WebView", "CellTrace.Presentation.Views", "CellTrace.Presentation.Behaviors"];

    [Test]
    public void CompiledDependenciesRespectLayerDirection()
    {
        using var assembly = AssemblyDefinition.ReadAssembly(typeof(WorkbookSnapshot).Assembly.Location);
        var types = assembly.MainModule.GetTypes()
            .Where(type => LayerOf(TypeNamespace(type)) is not null)
            .ToArray();
        foreach (var layer in Layers)
        {
            Assert.That(types.Any(type => LayerOf(TypeNamespace(type)) == layer), Is.True);
        }

        var violations = types.SelectMany(type =>
            Dependencies(type).Select(reference => (Source: type, Target: reference)))
            .Where(pair => Forbidden(LayerOf(TypeNamespace(pair.Source))!, TypeNamespace(pair.Target)))
            .Select(pair => $"{pair.Source.FullName} -> {pair.Target.FullName}")
            .Distinct()
            .OrderBy(item => item)
            .ToArray();

        Assert.That(violations.Length == 0, Is.True, string.Join(Environment.NewLine, violations));
    }

    /// <summary>View models stay free of WPF, WebView2 and the views so they can be tested without a window.</summary>
    [Test]
    public void ViewModelsDoNotDependOnUiFrameworks()
    {
        using var assembly = AssemblyDefinition.ReadAssembly(typeof(WorkbookSnapshot).Assembly.Location);
        var viewModels = assembly.MainModule.GetTypes()
            .Where(type => InNamespace(TypeNamespace(type), ViewModelNamespace))
            .ToArray();
        Assert.That(viewModels, Is.Not.Empty);

        var violations = viewModels.SelectMany(type =>
            Dependencies(type).Select(reference => (Source: type, Target: reference)))
            .Where(pair => ViewModelForbidden.Any(prefix => InNamespace(TypeNamespace(pair.Target), prefix)))
            .Select(pair => $"{pair.Source.FullName} -> {pair.Target.FullName}")
            .Distinct()
            .OrderBy(item => item)
            .ToArray();

        Assert.That(violations.Length == 0, Is.True, string.Join(Environment.NewLine, violations));
    }

    private static bool Forbidden(string source, string targetNamespace)
    {
        var target = LayerOf(targetNamespace);
        if (target is not null)
        {
            return target != source && target != "Domain"
                && !(target == "Application" && source is "Infrastructure" or "Presentation");
        }

        if (InNamespace(targetNamespace, "CellTrace"))
        {
            return true; // App is the composition root, not a dependency of a layer.
        }

        if (InNamespace(targetNamespace, "Microsoft.Extensions.DependencyInjection"))
        {
            return true; // Only the composition root uses the container; layers get dependencies through constructors.
        }

        if (source is "Domain" or "Application")
        {
            return OutsideLayers.Any(prefix => InNamespace(targetNamespace, prefix));
        }

        return source == "Presentation"
            ? InNamespace(targetNamespace, "ClosedXML") || InNamespace(targetNamespace, "DocumentFormat.OpenXml")
            : InNamespace(targetNamespace, "System.Windows") || InNamespace(targetNamespace, "Microsoft.Web.WebView2");
    }

    private static string? LayerOf(string ns) =>
        Layers.FirstOrDefault(layer => InNamespace(ns, $"CellTrace.{layer}"));

    private static bool InNamespace(string ns, string prefix) =>
        ns == prefix || ns.StartsWith(prefix + ".", StringComparison.Ordinal);

    private static string TypeNamespace(TypeReference type)
    {
        var element = type.GetElementType();
        return element.DeclaringType is null ? element.Namespace : TypeNamespace(element.DeclaringType);
    }

    private static IEnumerable<TypeReference> Dependencies(TypeDefinition type)
    {
        return Expand(type.BaseType)
            .Concat(type.Interfaces.SelectMany(item => Expand(item.InterfaceType)))
            .Concat(type.Fields.SelectMany(field => Expand(field.FieldType)))
            .Concat(type.Properties.SelectMany(property => Expand(property.PropertyType)))
            .Concat(type.Events.SelectMany(item => Expand(item.EventType)))
            .Concat(type.Methods.SelectMany(MethodDependencies));
    }

    private static IEnumerable<TypeReference> MethodDependencies(MethodDefinition method)
    {
        var signature = Expand(method.ReturnType)
            .Concat(method.Parameters.SelectMany(parameter => Expand(parameter.ParameterType)));

        return !method.HasBody ? signature : signature
            .Concat(method.Body.Variables.SelectMany(variable => Expand(variable.VariableType)))
            .Concat(method.Body.ExceptionHandlers.SelectMany(handler => Expand(handler.CatchType)))
            .Concat(method.Body.Instructions.SelectMany(instruction => OperandDependencies(instruction.Operand)));
    }

    private static IEnumerable<TypeReference> OperandDependencies(object? operand) =>
        operand switch
        {
            TypeReference type => Expand(type),
            MethodReference method => Expand(method.DeclaringType)
                .Concat(Expand(method.ReturnType))
                .Concat(method.Parameters.SelectMany(parameter => Expand(parameter.ParameterType)))
                .Concat(method is GenericInstanceMethod generic
                    ? generic.GenericArguments.SelectMany(Expand)
                    : Enumerable.Empty<TypeReference>()),
            FieldReference field => Expand(field.DeclaringType).Concat(Expand(field.FieldType)),
            _ => []
        };

    private static IEnumerable<TypeReference> Expand(TypeReference? type)
    {
        if (type is null || type is GenericParameter)
        {
            yield break;
        }

        yield return type.GetElementType();
        if (type is GenericInstanceType generic)
        {
            foreach (var argument in generic.GenericArguments.SelectMany(Expand))
            {
                yield return argument;
            }
        }
        else if (type is TypeSpecification specification)
        {
            foreach (var element in Expand(specification.ElementType))
            {
                yield return element;
            }
        }
    }
}
