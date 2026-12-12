// Title: Create a UnionRange covering A1:A3 and D1:D3 using WorksheetCollection in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create UnionRange for non‑contiguous cells A1:A3 and D1:D3 | WorksheetCollection.CreateUnionRange example with multiple areas in .NET | how to apply a style to a UnionRange using Aspose.Cells C# | set a common value for a UnionRange in an Aspose.Cells workbook | save a workbook after formatting a UnionRange with Aspose.Cells
// Tags: WorksheetCollection CreateUnionRange API | non‑contiguous cell range handling Aspose.Cells | union range visual formatting Aspose.Cells | assign value to union range Aspose.Cells | export workbook with union range Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, populates cells A1‑A3 and D1‑D3, uses WorksheetCollection.CreateUnionRange to build a UnionRange that spans those two areas, assigns a common value, applies a solid light‑yellow style, and saves the file as UnionRangeDemo.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook (contains one default worksheet)
        Workbook workbook = new Workbook();

        // Access the worksheet collection
        WorksheetCollection worksheets = workbook.Worksheets;

        // Reference the first worksheet (index 0)
        Worksheet sheet = worksheets[0];

        // Populate some sample data in the target ranges
        sheet.Cells["A1"].PutValue("A1");
        sheet.Cells["A2"].PutValue("A2");
        sheet.Cells["A3"].PutValue("A3");
        sheet.Cells["D1"].PutValue("D1");
        sheet.Cells["D2"].PutValue("D2");
        sheet.Cells["D3"].PutValue("D3");

        // Create a UnionRange that covers A1:A3 and D1:D3 using WorksheetCollection
        UnionRange unionRange = worksheets.CreateUnionRange("A1:A3,D1:D3", 0);

        // Optionally set a common value for the whole union range
        unionRange.Value = "Union";

        // Apply a visual style to the union range so it is easy to see
        Style style = workbook.CreateStyle();
        style.ForegroundColor = Color.LightYellow;
        style.Pattern = BackgroundType.Solid;
        unionRange.ApplyStyle(style, new StyleFlag { All = true });

        // Save the workbook to a file
        string outputPath = "UnionRangeDemo.xlsx";
        workbook.Save(outputPath);

        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}
