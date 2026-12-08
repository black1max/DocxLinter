namespace DocxLinter.Core.Models;

public enum OutlineNodeKind
{
    Document,
    Heading,
    Figure,
    Table
}

public sealed class DocumentOutlineNode
{
    public string Title { get; set; } = "";
    public OutlineNodeKind Kind { get; set; }
    public int HeadingLevel { get; set; }
    public int ParagraphIndex { get; set; }
    public int ViolationCount { get; set; }
    public bool HasViolations => ViolationCount > 0;
    public List<DocumentOutlineNode> Children { get; set; } = [];
}
