// Title: Create a composite named range by unioning three separate ranges and applying a custom style with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# union multiple ranges into a single named range | How to apply a custom cell style to a union range in Aspose.Cells | Example of creating and styling a composite named range using Aspose.Cells for .NET | C# code to combine A1:B2, D1:E2, G1:H2 into one named range with Aspose.Cells | Saving a workbook with a styled composite range as .xlsx using Aspose.Cells
// Tags: unionranges method Aspose.Cells | composite named range C# | custom cell style Aspose.Cells | apply style with StyleFlag Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example creates a new workbook, defines three separate ranges (A1:B2, D1:E2, G1:H2), unions them into a composite named range called "MyCompositeRange", builds a custom style with a light‑yellow fill and dark‑blue bold font, applies the style to the union range using a StyleFlag, and saves the result as CompositeNamedRange.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // -----------------------------------------------------------------
            // 2. Define three separate ranges and put some sample data
            // -----------------------------------------------------------------
            AsposeRange range1 = cells.CreateRange("A1:B2");
            range1[0, 0].PutValue("R1C1");
            range1[0, 1].PutValue(10);
            range1[1, 0].PutValue("R1C2");
            range1[1, 1].PutValue(20);

            AsposeRange range2 = cells.CreateRange("D1:E2");
            range2[0, 0].PutValue("R2C1");
            range2[0, 1].PutValue(30);
            range2[1, 0].PutValue("R2C2");
            range2[1, 1].PutValue(40);

            AsposeRange range3 = cells.CreateRange("G1:H2");
            range3[0, 0].PutValue("R3C1");
            range3[0, 1].PutValue(50);
            range3[1, 0].PutValue("R3C2");
            range3[1, 1].PutValue(60);

            // -----------------------------------------------------------------
            // 3. Create a UnionRange that combines the three ranges
            // -----------------------------------------------------------------
            UnionRange union = range1.UnionRanges(new AsposeRange[] { range2, range3 });

            // -----------------------------------------------------------------
            // 4. Assign a name to the composite range
            // -----------------------------------------------------------------
            union.Name = "MyCompositeRange";

            // -----------------------------------------------------------------
            // 5. Create a custom style
            // -----------------------------------------------------------------
            Style customStyle = workbook.CreateStyle();
            customStyle.ForegroundColor = Color.LightYellow;
            customStyle.Pattern = BackgroundType.Solid;
            customStyle.Font.Color = Color.DarkBlue;
            customStyle.Font.IsBold = true;
            customStyle.Font.Size = 12;

            // Apply all style attributes
            StyleFlag flag = new StyleFlag { All = true };

            // -----------------------------------------------------------------
            // 6. Apply the style to the union range
            // -----------------------------------------------------------------
            union.ApplyStyle(customStyle, flag);

            // -----------------------------------------------------------------
            // 7. Save the workbook
            // -----------------------------------------------------------------
            string outFile = "CompositeNamedRange.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            Console.WriteLine($"Composite named range '{union.Name}' covers: {union.RefersTo}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
