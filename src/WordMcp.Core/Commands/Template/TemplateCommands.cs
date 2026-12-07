using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Template;

/// <summary>
/// Word COM implementation of <see cref="ITemplateCommands"/>.
/// </summary>
public sealed class TemplateCommands : ITemplateCommands
{
    /// <inheritdoc />
    public TemplateInfoResult Get(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic template = doc.AttachedTemplate;

            return new TemplateInfoResult
            {
                Name = (string)template.Name,
                FullPath = (string)template.FullName,
                UpdateStylesOnOpen = (bool)doc.UpdateStylesOnOpen
            };
        });
    }

    /// <inheritdoc />
    public TemplateInfoResult Apply(IWordBatch batch, string templatePath, bool updateStyles = true)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);

        string fullPath = Path.GetFullPath(templatePath);
        if (!File.Exists(fullPath))
        {
            throw new FileNotFoundException($"Template file not found: '{fullPath}'.", fullPath);
        }

        string ext = Path.GetExtension(fullPath).ToLowerInvariant();
        if (ext is not (".dotx" or ".dotm" or ".dot"))
        {
            throw new ArgumentException(
                $"Unsupported template extension '{ext}'. Use .dotx, .dotm or .dot.",
                nameof(templatePath));
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            doc.AttachedTemplate = fullPath;
            doc.UpdateStylesOnOpen = updateStyles;

            if (updateStyles)
            {
                doc.CopyStylesFromTemplate(fullPath);
            }

            dynamic template = doc.AttachedTemplate;
            return new TemplateInfoResult
            {
                Name = (string)template.Name,
                FullPath = (string)template.FullName,
                UpdateStylesOnOpen = (bool)doc.UpdateStylesOnOpen,
                Message = $"Attached template '{(string)template.Name}'."
            };
        });
    }

    /// <inheritdoc />
    public BuildingBlockListResult ListBuildingBlocks(
        IWordBatch batch,
        string? gallery = null,
        string? category = null,
        int maxResults = 100)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxResults);

        int? wdGallery = gallery is null ? null : WordConversions.ToWdBuildingBlockType(gallery);

        return batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            app.Templates.LoadBuildingBlocks();

            var results = new List<BuildingBlockInfo>();
            int total = 0;

            foreach (dynamic template in app.Templates)
            {
                ct.ThrowIfCancellationRequested();
                dynamic entries = template.BuildingBlockEntries;
                int count = (int)entries.Count;

                for (int i = 1; i <= count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    dynamic entry = entries.Item(i);

                    if (wdGallery is int g && (int)entry.Type.Index != g)
                    {
                        continue;
                    }

                    string entryCategory = (string)entry.Category.Name;
                    if (!string.IsNullOrWhiteSpace(category)
                        && !entryCategory.Contains(category, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    total++;
                    if (results.Count < maxResults)
                    {
                        results.Add(new BuildingBlockInfo
                        {
                            Name = (string)entry.Name,
                            Gallery = (string)entry.Type.Name,
                            Category = entryCategory,
                            Description = (string?)entry.Description ?? string.Empty
                        });
                    }
                }
            }

            return new BuildingBlockListResult
            {
                TotalCount = total,
                BuildingBlocks = results,
                Message = total > results.Count
                    ? $"{total} building blocks found, first {results.Count} returned."
                    : $"{total} building block(s) found."
            };
        });
    }

    /// <inheritdoc />
    public OperationResult InsertBuildingBlock(
        IWordBatch batch,
        string name,
        string? gallery = null,
        string? category = null,
        int? paragraphIndex = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (paragraphIndex is int p)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(p, 1);
        }

        int? wdGallery = gallery is null ? null : WordConversions.ToWdBuildingBlockType(gallery);

        return batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic doc = ctx.Document;
            app.Templates.LoadBuildingBlocks();

            dynamic? matched = null;
            foreach (dynamic template in app.Templates)
            {
                ct.ThrowIfCancellationRequested();
                dynamic entries = template.BuildingBlockEntries;
                int count = (int)entries.Count;

                for (int i = 1; i <= count; i++)
                {
                    dynamic entry = entries.Item(i);
                    if (wdGallery is int g && (int)entry.Type.Index != g)
                    {
                        continue;
                    }

                    string entryCategory = (string)entry.Category.Name;
                    if (!string.IsNullOrWhiteSpace(category)
                        && !entryCategory.Contains(category, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string entryName = (string)entry.Name;
                    if (string.Equals(entryName, name, StringComparison.OrdinalIgnoreCase))
                    {
                        matched = entry;
                        break;
                    }

                    if (matched is null && entryName.Contains(name, StringComparison.OrdinalIgnoreCase))
                    {
                        matched = entry;
                    }
                }

                if (matched is not null)
                {
                    break;
                }
            }

            if (matched is null)
            {
                throw new KeyNotFoundException($"Building block '{name}' was not found.");
            }

            dynamic range;
            if (paragraphIndex is int idx)
            {
                int total = (int)doc.Paragraphs.Count;
                if (idx > total)
                {
                    throw new ArgumentOutOfRangeException(
                        nameof(paragraphIndex),
                        $"Paragraph {idx} does not exist. The document has {total} paragraph(s).");
                }

                range = doc.Paragraphs[idx].Range;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }
            else
            {
                range = doc.Content;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }

            matched.Insert(range, true);
            return OperationResult.Ok($"Inserted building block '{(string)matched.Name}'.");
        });
    }
}
