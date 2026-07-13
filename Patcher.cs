public static class Patcher
{
    const string FontName = "Meiryo UI";
    const int MsoTrue = -1;
    const int MsoGroup = 6;

    public static void PatchAll(dynamic prs)
    {
        PatchShapes(prs.SlideMaster.Shapes);
        foreach (dynamic layout in prs.SlideMaster.CustomLayouts)
            PatchShapes(layout.Shapes);
        foreach (dynamic slide in prs.Slides)
            PatchShapes(slide.Shapes);
    }

    static void PatchShapes(dynamic shapes)
    {
        foreach (dynamic shape in shapes)
            PatchShape(shape);
    }

    static void PatchShape(dynamic shape)
    {
        if ((int)shape.Type == MsoGroup)
        {
            foreach (dynamic child in shape.GroupItems)
                PatchShape(child);
            return;
        }

        if ((int)shape.HasTable == MsoTrue)
        {
            int rows = (int)shape.Table.Rows.Count;
            int cols = (int)shape.Table.Columns.Count;
            for (int r = 1; r <= rows; r++)
            for (int c = 1; c <= cols; c++)
                PatchTextRange(shape.Table.Cell(r, c).Shape.TextFrame.TextRange);
            return;
        }

        if ((int)shape.HasTextFrame == MsoTrue)
            PatchTextRange(shape.TextFrame.TextRange);
    }

    static void PatchTextRange(dynamic tr)
    {
        tr.Font.Name = FontName;
        tr.Font.NameFarEast = FontName;
    }
}
