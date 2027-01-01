// Title: Create a non‑contiguous named range with UnionRange and apply a custom style using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range from multiple non‑adjacent cells using UnionRanges | apply a custom style to a union range in a .NET workbook with Aspose.Cells | combine A1:B2, D1:E2, G1:H2 into a single named range using Aspose.Cells UnionRange | set background color and bold centered font for non‑contiguous cells in Aspose.Cells C# | save workbook with styled union named range as .xlsx using Aspose.Cells
// Tags: unionrange named range creation Aspose.Cells | custom style application to noncontiguous range C# | noncontiguous range formatting Aspose.Cells | xlsx workbook saving Aspose.Cells | styleflag all properties Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace UnionNamedRangeDemo
{
    // The example creates a new workbook, defines three separate ranges (A1:B2, D1:E2, G1:H2), merges them into a UnionRange, assigns the name "MyNonContiguousRange", builds a custom style with a light‑yellow fill and dark‑blue bold centered font, applies the style to the entire union range, and saves the file as UnionNamedRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate some sample data so the ranges are visible
                cells["A1"].PutValue("Item A1");
                cells["B2"].PutValue(10);
                cells["D1"].PutValue("Item D1");
                cells["E2"].PutValue(20);
                cells["G1"].PutValue("Item G1");
                cells["H2"].PutValue(30);

                // Define three non‑contiguous ranges
                AsposeRange range1 = cells.CreateRange("A1:B2");
                AsposeRange range2 = cells.CreateRange("D1:E2");
                AsposeRange range3 = cells.CreateRange("G1:H2");

                // Create a UnionRange that combines the three ranges
                UnionRange union = range1.UnionRanges(new AsposeRange[] { range2, range3 });

                // Assign a name to the union range (named range)
                union.Name = "MyNonContiguousRange";

                // Create a custom style
                Style customStyle = workbook.CreateStyle();
                customStyle.ForegroundColor = Color.LightYellow;
                customStyle.Pattern = BackgroundType.Solid;
                customStyle.Font.Color = Color.DarkBlue;
                customStyle.Font.IsBold = true;
                customStyle.Font.Size = 12;
                customStyle.HorizontalAlignment = TextAlignmentType.Center;
                customStyle.VerticalAlignment = TextAlignmentType.Center;

                // Define which style attributes should be applied
                StyleFlag flag = new StyleFlag { All = true };

                // Apply the style to the entire union range
                union.ApplyStyle(customStyle, flag);

                // Save the workbook
                string outputPath = "UnionNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Named range '{union.Name}' spans: {union.RefersTo}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the union named range:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
