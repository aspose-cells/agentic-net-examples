// Title: Create a custom cell style with borders, fill, and font and apply it to a union of two ranges using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply custom style to non‑contiguous cells | How to create a UnionRange and set border, fill, and font in Aspose.Cells | Using StyleFlag to apply a solid fill and red border to multiple ranges in Aspose.Cells .NET | C# example for formatting A1:B2 and C3:D4 with a custom style in Aspose.Cells | Apply Arial bold blue font with yellow background to a union of ranges in Aspose.Cells
// Tags: custom cell style with borders Aspose.Cells | unionrange formatting Aspose.Cells C# | styleflag all true Aspose.Cells | solid fill and font styling Aspose.Cells | noncontiguous range styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsCustomStyleUnion
{
    // The example creates a new workbook, defines a custom style featuring an Arial bold blue font, solid yellow fill, and thin red borders, builds two separate ranges (A1:B2 and C3:D4), merges them into a UnionRange, applies the style to the entire union using a StyleFlag, and saves the workbook as CustomStyleUnionRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Define a custom style (font, fill, border)
                Style customStyle = workbook.CreateStyle();

                // Font settings
                customStyle.Font.Name = "Arial";
                customStyle.Font.Size = 12;
                customStyle.Font.Color = Color.Blue;
                customStyle.Font.IsBold = true;

                // Fill settings (solid yellow background)
                customStyle.ForegroundColor = Color.Yellow;
                customStyle.Pattern = BackgroundType.Solid;

                // Border settings (thin red border on all sides)
                customStyle.SetBorder(BorderType.BottomBorder, CellBorderType.Thin, Color.Red);
                customStyle.SetBorder(BorderType.TopBorder, CellBorderType.Thin, Color.Red);
                customStyle.SetBorder(BorderType.LeftBorder, CellBorderType.Thin, Color.Red);
                customStyle.SetBorder(BorderType.RightBorder, CellBorderType.Thin, Color.Red);

                // 3. Create two separate ranges that will be united
                // First range: A1:B2
                Aspose.Cells.Range range1 = worksheet.Cells.CreateRange("A1:B2");
                range1[0, 0].PutValue("R1C1");
                range1[0, 1].PutValue("R1C2");
                range1[1, 0].PutValue("R2C1");
                range1[1, 1].PutValue("R2C2");

                // Second range: C3:D4
                Aspose.Cells.Range range2 = worksheet.Cells.CreateRange("C3:D4");
                range2[0, 0].PutValue("R3C3");
                range2[0, 1].PutValue("R3C4");
                range2[1, 0].PutValue("R4C3");
                range2[1, 1].PutValue("R4C4");

                // 4. Build a UnionRange that represents the union of the two ranges
                UnionRange union = range1.UnionRanges(new Aspose.Cells.Range[] { range2 });

                // 5. Apply the custom style to the whole union
                StyleFlag flag = new StyleFlag { All = true };
                union.ApplyStyle(customStyle, flag);

                // 6. Save the workbook
                string outputPath = "CustomStyleUnionRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Runtime safety: report any errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
