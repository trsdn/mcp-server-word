using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Review;

/// <summary>
/// Document protection, inspection, spelling/grammar proofing, language, compare and merge.
/// </summary>
[ServiceCategory("review", "Review")]
[McpTool("review",
    Title = "Protection, Proofing, Language, Compare and Merge Operations",
    Description = "Document protection, inspection, proofing, language, compare and merge operations. "
        + "review(get-protection|protect|unprotect, session_id, ...) manages document editing restrictions. "
        + "review(inspect, session_id, remove_types=['comments','personal-info']) inspects and optionally strips metadata/comments/revisions. "
        + "review(check-spelling, session_id) returns spelling and grammar errors with suggestions. "
        + "review(set-language, session_id, language='de-DE') sets the proofing language for the document or a range. "
        + "review(compare|merge, session_id, revised_path='C:\\\\...\\\\v2.docx', output_path='C:\\\\...\\\\diff.docx') compares or merges two documents.")]
public interface IReviewCommands
{
    /// <summary>Reads the current document protection status.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The protection status.</returns>
    [ServiceAction("get-protection")]
    ProtectionResult GetProtection(IWordBatch batch);

    /// <summary>Applies editing protection to the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="protectionType">Protection type: <c>read-only</c>, <c>comments</c>, <c>forms</c> or <c>revisions</c>.</param>
    /// <param name="password">Optional password required to unprotect the document.</param>
    /// <returns>The protection status after applying protection.</returns>
    [ServiceAction("protect")]
    ProtectionResult Protect(IWordBatch batch, string protectionType, string? password = null);

    /// <summary>Removes editing protection from the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="password">Optional password if the document was protected with one.</param>
    /// <returns>The protection status after unprotecting.</returns>
    [ServiceAction("unprotect")]
    ProtectionResult Unprotect(IWordBatch batch, string? password = null);

    /// <summary>Inspects the document for comments, revisions and metadata, and optionally strips requested categories.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="removeTypes">Optional categories to strip: <c>comments</c>, <c>revisions</c>, <c>personal-info</c>, <c>properties</c>, <c>ink</c> or <c>all</c>.</param>
    /// <returns>Inspection findings and removed categories.</returns>
    [ServiceAction("inspect")]
    InspectResult Inspect(IWordBatch batch, IReadOnlyList<string>? removeTypes = null);

    /// <summary>Checks the document for spelling and grammatical errors and returns suggestions.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="maxErrors">Maximum number of errors to return. Defaults to 100.</param>
    /// <param name="includeGrammar">Whether to also check grammar errors. Defaults to <c>true</c>.</param>
    /// <returns>The proofing results.</returns>
    [ServiceAction("check-spelling")]
    ProofingResult CheckSpelling(IWordBatch batch, int maxErrors = 100, bool includeGrammar = true);

    /// <summary>Sets the proofing language for the entire document or a character range.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="language">Language tag such as <c>de-DE</c>, <c>en-US</c>, <c>en-GB</c>, <c>fr-FR</c> or numeric LCID.</param>
    /// <param name="start">Optional 0-based start character offset.</param>
    /// <param name="end">Optional exclusive end character offset.</param>
    /// <param name="noProofing">Optional flag to disable proofing on the target range.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-language")]
    OperationResult SetLanguage(
        IWordBatch batch,
        string language,
        int? start = null,
        int? end = null,
        bool? noProofing = null);

    /// <summary>Compares the open document (original) against a revised document and saves the redline comparison.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="revisedPath">Absolute path to the revised document to compare against.</param>
    /// <param name="outputPath">Absolute path to save the comparison document (.docx, .pdf, etc.).</param>
    /// <param name="author">Optional reviewer label for tracked differences.</param>
    /// <returns>The produced comparison file metadata.</returns>
    [ServiceAction("compare")]
    ExportResult Compare(IWordBatch batch, string revisedPath, string outputPath, string? author = null);

    /// <summary>Merges tracked changes and comments from another document into the open document (or saves to a new file).</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="revisedPath">Absolute path to the document whose changes should be merged.</param>
    /// <param name="outputPath">Optional output path; when omitted the merge is applied to the open document.</param>
    /// <returns>The result of the merge operation.</returns>
    [ServiceAction("merge")]
    OperationResult Merge(IWordBatch batch, string revisedPath, string? outputPath = null);
}
