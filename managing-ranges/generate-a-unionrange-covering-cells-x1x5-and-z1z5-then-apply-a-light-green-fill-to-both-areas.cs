// Title: Create a UnionRange for cells X1:X5 and Z1:Z5 and apply a light‑green fill using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create UnionRange with multiple areas X1:X5 Z1:Z5 | How to apply a solid light green background to non‑contiguous cells in Aspose.Cells | C# example for styling a UnionRange in Aspose.Cells | Set style for separate ranges X1:X5 and Z1:Z5 with Aspose.Cells .NET | Save workbook after coloring UnionRange using Aspose.Cells C#
// Tags: unionrange creation aspose.cells c# | solid fill style aspose.cells | noncontiguous cell styling aspose.cells | light green background aspose.cells | workbook save xlsx aspose.cells c#

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a new workbook, defines a UnionRange that spans X1:X5 and Z1:Z5, builds a style with a solid light‑green fill, applies the style to the entire UnionRange, optionally sets a value, and saves the file as UnionRangeLightGreen.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Create a UnionRange that covers X1:X5 and Z1:Z5
        // The address string can contain multiple areas separated by commas
        UnionRange unionRange = workbook.Worksheets.CreateUnionRange("X1:X5,Z1:Z5", 0);

        // Define a style with a light green solid fill
        Style greenStyle = workbook.CreateStyle();
        greenStyle.Pattern = BackgroundType.Solid;
        greenStyle.ForegroundColor = Color.LightGreen;

        // Apply the style to the entire union range
        StyleFlag flag = new StyleFlag { All = true };
        unionRange.ApplyStyle(greenStyle, flag);

        // (Optional) Set a value to the union range so the cells are not empty
        unionRange.Value = "Union";

        // Save the workbook
        string outputPath = "UnionRangeLightGreen.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to {outputPath}");
    }
}
