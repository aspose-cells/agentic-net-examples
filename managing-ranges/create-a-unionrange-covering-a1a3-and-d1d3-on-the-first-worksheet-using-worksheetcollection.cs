// Title: Create a UnionRange for cells A1:A3 and D1:D3 using Aspose.Cells WorksheetCollection in C#
// Common Searches: how to create a union range for A1:A3 and D1:D3 with Aspose.Cells in C# | using WorksheetCollection to define a non‑contiguous UnionRange in Aspose.Cells .NET | apply a solid background style to a UnionRange with Aspose.Cells | set a single value for multiple separate ranges using Aspose.Cells C# | save a workbook after creating a UnionRange in Aspose.Cells
// Tags: Aspose.Cells CreateUnionRange API | non contiguous UnionRange Aspose.Cells | apply solid background style UnionRange C# | set value for multiple ranges Aspose.Cells | WorksheetCollection union range example

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, fills cells A1:A3 and D1:D3 with sample data, constructs a UnionRange that spans those non‑adjacent ranges via Worksheets.CreateUnionRange, assigns the text "Union" to the entire range, applies a light‑yellow solid background style, and saves the file as UnionRangeDemo.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate some sample data in the target cells
        for (int row = 0; row < 3; row++)
        {
            worksheet.Cells[row, 0].PutValue($"A{row + 1}");
            worksheet.Cells[row, 3].PutValue($"D{row + 1}");
        }

        // Create a UnionRange that covers A1:A3 and D1:D3 using WorksheetCollection
        UnionRange unionRange = workbook.Worksheets.CreateUnionRange("A1:A3,D1:D3", 0);

        // Set a value for the entire union range
        unionRange.Value = "Union";

        // Apply a style to make the union range visible
        Style style = workbook.CreateStyle();
        style.ForegroundColor = Color.LightYellow;
        style.Pattern = BackgroundType.Solid;
        unionRange.ApplyStyle(style, new StyleFlag { All = true });

        // Save the workbook
        workbook.Save("UnionRangeDemo.xlsx");
        Console.WriteLine("Workbook saved as UnionRangeDemo.xlsx");
    }
}
