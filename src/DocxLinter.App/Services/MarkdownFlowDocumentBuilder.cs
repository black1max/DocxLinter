using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;

namespace DocxLinter.App.Services;

public sealed class ManualSectionItem
{
    public string Title { get; init; } = "";
    public int Level { get; init; }
    public Block TargetBlock { get; init; } = null!;
    public string DisplayTitle => Level switch
    {
        1 => Title,
        2 => Title,
        _ => "  " + Title
    };
    public FontWeight FontWeight => Level <= 2 ? FontWeights.SemiBold : FontWeights.Normal;
    public Thickness Margin => Level <= 2 ? new Thickness(0, 4, 0, 2) : new Thickness(8, 1, 0, 1);
}

public static class MarkdownFlowDocumentBuilder
{
    private static readonly Brush AccentBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
    private static readonly Brush HeadingBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
    private static readonly Brush BodyBrush = new SolidColorBrush(Color.FromRgb(30, 41, 59));
    private static readonly Brush CodeBgBrush = new SolidColorBrush(Color.FromRgb(241, 245, 249));
    private static readonly Brush InlineCodeBgBrush = new SolidColorBrush(Color.FromRgb(226, 232, 240));
    private static readonly Brush BorderBrush = new SolidColorBrush(Color.FromRgb(203, 213, 225));
    private static readonly Brush TableHeaderBgBrush = new SolidColorBrush(Color.FromRgb(241, 245, 249));
    private static readonly Brush QuoteBgBrush = new SolidColorBrush(Color.FromRgb(239, 246, 255));
    private static readonly Brush HighlightBgBrush = new SolidColorBrush(Color.FromRgb(254, 240, 138));

    private static readonly Regex TableSeparatorRegex = new(@"^\|?[\s:\-]+\|", RegexOptions.Compiled);
    private static readonly Regex OrderedListRegex = new(@"^(\s*)\d+\.\s+(.*)$", RegexOptions.Compiled);

    public static (FlowDocument Document, List<ManualSectionItem> Sections, Block? FirstMatchBlock) Build(
        string markdown,
        string? searchKeyword = null)
    {
        var doc = new FlowDocument
        {
            FontFamily = new FontFamily("Yu Gothic UI, Meiryo UI, Segoe UI"),
            FontSize = 14,
            Foreground = BodyBrush,
            PagePadding = new Thickness(28, 22, 28, 32),
            ColumnWidth = double.PositiveInfinity
        };

        var sections = new List<ManualSectionItem>();
        Block? firstMatch = null;
        string? keyword = string.IsNullOrWhiteSpace(searchKeyword) ? null : searchKeyword.Trim();

        var lines = markdown.Replace("\r\n", "\n").Split('\n');
        int i = 0;

        while (i < lines.Length)
        {
            var line = lines[i];
            var trimmed = line.Trim();

            if (string.IsNullOrEmpty(trimmed) || trimmed == "---")
            {
                if (trimmed == "---")
                {
                    doc.Blocks.Add(new BlockUIContainer(new System.Windows.Controls.Separator
                    {
                        Margin = new Thickness(0, 10, 0, 10),
                        Background = BorderBrush
                    }));
                }
                i++;
                continue;
            }

            // Fenced code block
            if (trimmed.StartsWith("```", StringComparison.Ordinal))
            {
                i++;
                var codeLines = new List<string>();
                while (i < lines.Length && !lines[i].TrimStart().StartsWith("```", StringComparison.Ordinal))
                {
                    codeLines.Add(lines[i]);
                    i++;
                }
                if (i < lines.Length) i++;

                var codePara = new Paragraph
                {
                    FontFamily = new FontFamily("Consolas, Yu Gothic UI"),
                    FontSize = 12.5,
                    Background = CodeBgBrush,
                    BorderBrush = BorderBrush,
                    BorderThickness = new Thickness(1),
                    Padding = new Thickness(12, 10, 12, 10),
                    Margin = new Thickness(0, 6, 0, 10)
                };
                AddTextWithHighlight(codePara.Inlines, string.Join("\n", codeLines), keyword, ref firstMatch, codePara);
                doc.Blocks.Add(codePara);
                continue;
            }

            // Headings
            int hLevel = 0;
            while (hLevel < trimmed.Length && hLevel < 4 && trimmed[hLevel] == '#') hLevel++;
            if (hLevel > 0 && hLevel < trimmed.Length && trimmed[hLevel] == ' ')
            {
                var headingText = trimmed[(hLevel + 1)..].Trim();
                var hp = new Paragraph
                {
                    Foreground = HeadingBrush,
                    FontWeight = FontWeights.Bold,
                    FontSize = hLevel switch { 1 => 22, 2 => 18, 3 => 15.5, _ => 14 },
                    Margin = hLevel switch
                    {
                        1 => new Thickness(0, 4, 0, 12),
                        2 => new Thickness(0, 18, 0, 8),
                        _ => new Thickness(0, 12, 0, 6)
                    },
                    Padding = hLevel <= 2 ? new Thickness(0, 0, 0, 4) : new Thickness(0),
                    BorderBrush = hLevel <= 2 ? BorderBrush : null,
                    BorderThickness = hLevel <= 2 ? new Thickness(0, 0, 0, 1) : new Thickness(0)
                };
                AddInlineFormatted(hp.Inlines, headingText, keyword, ref firstMatch, hp);
                doc.Blocks.Add(hp);

                if (hLevel <= 3)
                {
                    sections.Add(new ManualSectionItem
                    {
                        Title = headingText,
                        Level = hLevel,
                        TargetBlock = hp
                    });
                }
                i++;
                continue;
            }

            // Markdown Table
            if (trimmed.StartsWith('|') && i + 1 < lines.Length && TableSeparatorRegex.IsMatch(lines[i + 1].Trim()))
            {
                var table = new Table
                {
                    CellSpacing = 0,
                    Margin = new Thickness(0, 6, 0, 12),
                    BorderBrush = BorderBrush,
                    BorderThickness = new Thickness(1)
                };

                var headerCells = SplitTableRow(trimmed);
                for (int c = 0; c < headerCells.Count; c++)
                {
                    table.Columns.Add(new TableColumn
                    {
                        Width = c == 0 ? new GridLength(110) : GridLength.Auto
                    });
                }

                var rowGroup = new TableRowGroup();
                var headerRow = new TableRow { Background = TableHeaderBgBrush };
                foreach (var cellText in headerCells)
                {
                    var cp = new Paragraph { FontWeight = FontWeights.SemiBold, Margin = new Thickness(0) };
                    AddInlineFormatted(cp.Inlines, cellText, keyword, ref firstMatch, cp);
                    headerRow.Cells.Add(new TableCell(cp)
                    {
                        BorderBrush = BorderBrush,
                        BorderThickness = new Thickness(0, 0, 1, 1),
                        Padding = new Thickness(8, 6, 8, 6)
                    });
                }
                rowGroup.Rows.Add(headerRow);
                i += 2; // skip header + separator

                while (i < lines.Length && lines[i].Trim().StartsWith('|'))
                {
                    var rowCells = SplitTableRow(lines[i].Trim());
                    var tr = new TableRow();
                    for (int c = 0; c < headerCells.Count; c++)
                    {
                        var text = c < rowCells.Count ? rowCells[c] : "";
                        var cp = new Paragraph { Margin = new Thickness(0) };
                        AddInlineFormatted(cp.Inlines, text, keyword, ref firstMatch, cp);
                        tr.Cells.Add(new TableCell(cp)
                        {
                            BorderBrush = BorderBrush,
                            BorderThickness = new Thickness(0, 0, 1, 1),
                            Padding = new Thickness(8, 5, 8, 5)
                        });
                    }
                    rowGroup.Rows.Add(tr);
                    i++;
                }

                table.RowGroups.Add(rowGroup);
                doc.Blocks.Add(table);
                continue;
            }

            // Blockquote
            if (trimmed.StartsWith("> ", StringComparison.Ordinal))
            {
                var quoteText = trimmed[2..];
                var qp = new Paragraph
                {
                    Background = QuoteBgBrush,
                    BorderBrush = AccentBrush,
                    BorderThickness = new Thickness(4, 0, 0, 0),
                    Padding = new Thickness(12, 8, 12, 8),
                    Margin = new Thickness(0, 6, 0, 8)
                };
                AddInlineFormatted(qp.Inlines, quoteText, keyword, ref firstMatch, qp);
                doc.Blocks.Add(qp);
                i++;
                continue;
            }

            // Unordered list
            if (IsBulletLine(line, out _))
            {
                var list = new List
                {
                    MarkerStyle = TextMarkerStyle.Disc,
                    Margin = new Thickness(0, 2, 0, 8),
                    Padding = new Thickness(22, 0, 0, 0)
                };
                while (i < lines.Length && IsBulletLine(lines[i], out var itemText))
                {
                    var lp = new Paragraph { Margin = new Thickness(0, 2, 0, 2), LineHeight = 22 };
                    AddInlineFormatted(lp.Inlines, itemText, keyword, ref firstMatch, lp);
                    list.ListItems.Add(new ListItem(lp));
                    i++;
                }
                doc.Blocks.Add(list);
                continue;
            }

            // Ordered list
            var ordMatch = OrderedListRegex.Match(line);
            if (ordMatch.Success)
            {
                var list = new List
                {
                    MarkerStyle = TextMarkerStyle.Decimal,
                    Margin = new Thickness(0, 2, 0, 8),
                    Padding = new Thickness(24, 0, 0, 0)
                };
                while (i < lines.Length)
                {
                    var m = OrderedListRegex.Match(lines[i]);
                    if (!m.Success) break;
                    var lp = new Paragraph { Margin = new Thickness(0, 2, 0, 2), LineHeight = 22 };
                    AddInlineFormatted(lp.Inlines, m.Groups[2].Value, keyword, ref firstMatch, lp);
                    list.ListItems.Add(new ListItem(lp));
                    i++;
                }
                doc.Blocks.Add(list);
                continue;
            }

            // Normal paragraph
            var para = new Paragraph { Margin = new Thickness(0, 4, 0, 8), LineHeight = 22 };
            AddInlineFormatted(para.Inlines, trimmed, keyword, ref firstMatch, para);
            doc.Blocks.Add(para);
            i++;
        }

        return (doc, sections, firstMatch);
    }

    private static bool IsBulletLine(string line, out string text)
    {
        var t = line.TrimStart();
        if (t.StartsWith("* ", StringComparison.Ordinal) || t.StartsWith("- ", StringComparison.Ordinal))
        {
            text = t[2..];
            return true;
        }
        text = "";
        return false;
    }

    private static List<string> SplitTableRow(string row)
    {
        var trimmed = row.Trim();
        if (trimmed.StartsWith('|')) trimmed = trimmed[1..];
        if (trimmed.EndsWith('|')) trimmed = trimmed[..^1];
        return trimmed.Split('|').Select(c => c.Trim()).ToList();
    }

    private static void AddInlineFormatted(
        InlineCollection inlines,
        string text,
        string? keyword,
        ref Block? firstMatch,
        Block ownerBlock)
    {
        // Tokenize **bold** and `code`
        int pos = 0;
        while (pos < text.Length)
        {
            int nextBold = text.IndexOf("**", pos, StringComparison.Ordinal);
            int nextCode = text.IndexOf('`', pos);

            int nextSpecial = -1;
            bool isBold = false;
            if (nextBold >= 0 && (nextCode < 0 || nextBold < nextCode))
            {
                nextSpecial = nextBold;
                isBold = true;
            }
            else if (nextCode >= 0)
            {
                nextSpecial = nextCode;
            }

            if (nextSpecial < 0)
            {
                AddTextWithHighlight(inlines, text[pos..], keyword, ref firstMatch, ownerBlock);
                break;
            }

            if (nextSpecial > pos)
            {
                AddTextWithHighlight(inlines, text[pos..nextSpecial], keyword, ref firstMatch, ownerBlock);
            }

            if (isBold)
            {
                int endBold = text.IndexOf("**", nextSpecial + 2, StringComparison.Ordinal);
                if (endBold < 0)
                {
                    AddTextWithHighlight(inlines, text[nextSpecial..], keyword, ref firstMatch, ownerBlock);
                    break;
                }
                var boldText = text[(nextSpecial + 2)..endBold];
                var span = new Bold();
                AddTextWithHighlight(span.Inlines, boldText, keyword, ref firstMatch, ownerBlock);
                inlines.Add(span);
                pos = endBold + 2;
            }
            else
            {
                int endCode = text.IndexOf('`', nextSpecial + 1);
                if (endCode < 0)
                {
                    AddTextWithHighlight(inlines, text[nextSpecial..], keyword, ref firstMatch, ownerBlock);
                    break;
                }
                var codeText = text[(nextSpecial + 1)..endCode];
                var run = new Run(codeText)
                {
                    FontFamily = new FontFamily("Consolas, Yu Gothic UI"),
                    Background = InlineCodeBgBrush
                };
                if (keyword is not null && codeText.Contains(keyword, StringComparison.OrdinalIgnoreCase))
                {
                    run.Background = HighlightBgBrush;
                    firstMatch ??= ownerBlock;
                }
                inlines.Add(run);
                pos = endCode + 1;
            }
        }
    }

    private static void AddTextWithHighlight(
        InlineCollection inlines,
        string text,
        string? keyword,
        ref Block? firstMatch,
        Block ownerBlock)
    {
        if (string.IsNullOrEmpty(text)) return;
        if (string.IsNullOrEmpty(keyword))
        {
            inlines.Add(new Run(text));
            return;
        }

        int pos = 0;
        while (pos < text.Length)
        {
            int idx = text.IndexOf(keyword, pos, StringComparison.OrdinalIgnoreCase);
            if (idx < 0)
            {
                inlines.Add(new Run(text[pos..]));
                break;
            }
            if (idx > pos)
            {
                inlines.Add(new Run(text[pos..idx]));
            }
            inlines.Add(new Run(text[idx..(idx + keyword.Length)])
            {
                Background = HighlightBgBrush,
                FontWeight = FontWeights.SemiBold
            });
            firstMatch ??= ownerBlock;
            pos = idx + keyword.Length;
        }
    }
}
