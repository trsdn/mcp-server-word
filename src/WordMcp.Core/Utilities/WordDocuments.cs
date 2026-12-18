namespace WordMcp.Core.Utilities;

/// <summary>
/// Facts about a whole Word document that several commands need.
/// </summary>
public static class WordDocuments
{
    /// <summary>
    /// Whether the main text holds nothing but Word's final paragraph mark, as in a newly created document.
    /// </summary>
    /// <param name="document">The Word <c>Document</c> COM object.</param>
    /// <returns><see langword="true"/> when the document has no text, table or inline object yet.</returns>
    public static bool IsBlank(dynamic document) => (int)document.Content.End <= 1;
}
