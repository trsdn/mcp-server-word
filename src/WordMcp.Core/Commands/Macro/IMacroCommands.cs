using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Macro;

/// <summary>
/// VBA macros and Word COM Add-ins.
/// </summary>
[ServiceCategory("macro", "Macro")]
[McpTool("macro",
    Title = "VBA Macro and COM Add-in Operations",
    Description = "VBA macro and COM Add-in management. "
        + "macro(list-modules|get-module|import-module|delete-module, session_id, ...) inspects or updates VBA modules (requires 'Trust access to the VBA project object model' in Word Trust Center and a .docm/.dotm document). "
        + "macro(run, session_id, macro_name='Module1.MyMacro') runs a macro. "
        + "macro(list-addins|set-addin-state, session_id, ...) lists or toggles installed Word COM Add-ins.")]
public interface IMacroCommands
{
    /// <summary>Lists all VBA modules in the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The VBA modules.</returns>
    [ServiceAction("list-modules")]
    VbaModuleListResult ListModules(IWordBatch batch);

    /// <summary>Reads the VBA source code of a module.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="moduleName">Exact VBA module name.</param>
    /// <returns>The module source code.</returns>
    [ServiceAction("get-module")]
    VbaModuleCodeResult GetModule(IWordBatch batch, string moduleName);

    /// <summary>Creates or replaces a VBA module with the given source code.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="moduleName">Target VBA module name.</param>
    /// <param name="code">VBA source code.</param>
    /// <param name="moduleType">Module type: <c>standard</c> (default) or <c>class</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("import-module")]
    OperationResult ImportModule(IWordBatch batch, string moduleName, string code, string moduleType = "standard");

    /// <summary>Deletes a VBA module from the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="moduleName">Exact VBA module name to delete.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("delete-module")]
    OperationResult DeleteModule(IWordBatch batch, string moduleName);

    /// <summary>Runs a VBA macro by name.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="macroName">Macro name, for example <c>Module1.MyMacro</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("run")]
    OperationResult Run(IWordBatch batch, string macroName);

    /// <summary>Lists all Word COM Add-ins and their connection state.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The registered COM Add-ins.</returns>
    [ServiceAction("list-addins")]
    ComAddInListResult ListAddIns(IWordBatch batch);

    /// <summary>Connects or disconnects a Word COM Add-in by ProgId or description.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="name">COM Add-in ProgId or description.</param>
    /// <param name="connected">Whether the add-in should be connected (<c>true</c>) or disconnected (<c>false</c>).</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-addin-state")]
    OperationResult SetAddInState(IWordBatch batch, string name, bool connected);
}
