using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Macro;

/// <summary>
/// Word COM implementation of <see cref="IMacroCommands"/>.
/// </summary>
public sealed class MacroCommands : IMacroCommands
{
    /// <inheritdoc />
    public VbaModuleListResult ListModules(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic components = GetVbComponents(ctx.Document);
            int total = (int)components.Count;
            var list = new List<VbaModuleInfo>(total);

            for (int i = 1; i <= total; i++)
            {
                ct.ThrowIfCancellationRequested();
                dynamic comp = components.Item(i);
                int lines = 0;
                try
                {
                    lines = (int)comp.CodeModule.CountOfLines;
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                }

                list.Add(new VbaModuleInfo
                {
                    Name = (string)comp.Name,
                    ModuleType = DescribeModuleType((int)comp.Type),
                    LineCount = lines
                });
            }

            return new VbaModuleListResult
            {
                TotalCount = total,
                Modules = list
            };
        });
    }

    /// <inheritdoc />
    public VbaModuleCodeResult GetModule(IWordBatch batch, string moduleName)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(moduleName);

        return batch.Execute((ctx, ct) =>
        {
            dynamic components = GetVbComponents(ctx.Document);
            dynamic comp = FindComponent(components, moduleName);
            int lines = (int)comp.CodeModule.CountOfLines;
            string code = lines > 0 ? (string)comp.CodeModule.Lines(1, lines) : string.Empty;

            return new VbaModuleCodeResult
            {
                Name = (string)comp.Name,
                ModuleType = DescribeModuleType((int)comp.Type),
                Code = code
            };
        });
    }

    /// <inheritdoc />
    public OperationResult ImportModule(IWordBatch batch, string moduleName, string code, string moduleType = "standard")
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(moduleName);
        ArgumentNullException.ThrowIfNull(code);

        int vbType = WordConversions.ToVbaModuleType(moduleType);

        batch.Execute((ctx, ct) =>
        {
            dynamic components = GetVbComponents(ctx.Document);
            dynamic? existing = TryFindComponent(components, moduleName);

            if (existing is not null)
            {
                dynamic cm = existing.CodeModule;
                int lines = (int)cm.CountOfLines;
                if (lines > 0)
                {
                    cm.DeleteLines(1, lines);
                }

                cm.AddFromString(code);
            }
            else
            {
                dynamic added = components.Add(vbType);
                added.Name = moduleName;
                added.CodeModule.AddFromString(code);
            }
        });

        return OperationResult.Ok($"Imported VBA module '{moduleName}'.");
    }

    /// <inheritdoc />
    public OperationResult DeleteModule(IWordBatch batch, string moduleName)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(moduleName);

        batch.Execute((ctx, ct) =>
        {
            dynamic components = GetVbComponents(ctx.Document);
            dynamic comp = FindComponent(components, moduleName);
            components.Remove(comp);
        });

        return OperationResult.Ok($"Deleted VBA module '{moduleName}'.");
    }

    /// <inheritdoc />
    public OperationResult Run(IWordBatch batch, string macroName)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(macroName);

        batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            app.Run(macroName);
        });

        return OperationResult.Ok($"Executed macro '{macroName}'.");
    }

    /// <inheritdoc />
    public ComAddInListResult ListAddIns(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic addIns = app.COMAddIns;
            int total = (int)addIns.Count;
            var list = new List<ComAddInInfo>(total);

            for (int i = 1; i <= total; i++)
            {
                ct.ThrowIfCancellationRequested();
                dynamic item = addIns.Item(i);
                list.Add(new ComAddInInfo
                {
                    ProgId = (string?)item.ProgId ?? string.Empty,
                    Description = (string?)item.Description ?? string.Empty,
                    Connected = (bool)item.Connect
                });
            }

            return new ComAddInListResult
            {
                TotalCount = total,
                AddIns = list
            };
        });
    }

    /// <inheritdoc />
    public OperationResult SetAddInState(IWordBatch batch, string name, bool connected)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic addIns = app.COMAddIns;
            int total = (int)addIns.Count;

            for (int i = 1; i <= total; i++)
            {
                dynamic item = addIns.Item(i);
                string progId = (string?)item.ProgId ?? string.Empty;
                string desc = (string?)item.Description ?? string.Empty;

                if (string.Equals(progId, name, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(desc, name, StringComparison.OrdinalIgnoreCase))
                {
                    item.Connect = connected;
                    return;
                }
            }

            throw new KeyNotFoundException($"COM Add-in '{name}' was not found.");
        });

        return OperationResult.Ok($"COM Add-in '{name}' {(connected ? "connected" : "disconnected")}.");
    }

    private static dynamic GetVbComponents(dynamic doc)
    {
        try
        {
            return doc.VBProject.VBComponents;
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            throw new InvalidOperationException(
                "Cannot access the VBA project. Enable 'Trust access to the VBA project object model' " +
                "in Word (File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings).",
                ex);
        }
    }

    private static dynamic? TryFindComponent(dynamic components, string moduleName)
    {
        int total = (int)components.Count;
        for (int i = 1; i <= total; i++)
        {
            dynamic comp = components.Item(i);
            if (string.Equals((string)comp.Name, moduleName, StringComparison.OrdinalIgnoreCase))
            {
                return comp;
            }
        }

        return null;
    }

    private static dynamic FindComponent(dynamic components, string moduleName)
        => TryFindComponent(components, moduleName)
           ?? throw new KeyNotFoundException($"VBA module '{moduleName}' was not found.");

    private static string DescribeModuleType(int type) => type switch
    {
        ComInteropConstants.VbextStdModule => "standard",
        ComInteropConstants.VbextClassModule => "class",
        ComInteropConstants.VbextMsForm => "form",
        ComInteropConstants.VbextDocument => "document",
        _ => "other"
    };
}
