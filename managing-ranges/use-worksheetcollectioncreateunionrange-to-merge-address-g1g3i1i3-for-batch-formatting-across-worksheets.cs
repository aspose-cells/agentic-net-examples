// Title: Apply the same style to a non‑contiguous range (G1:G3, I1:I3) across all worksheets using WorksheetCollection.CreateUnionRange in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply formatting to union range on every sheet | WorksheetCollection.CreateUnionRange batch style example | how to set background color for G1:G3 and I1:I3 in multiple worksheets Aspose.Cells | C# code to style non‑contiguous cells across all worksheets in an Excel workbook | using Aspose.Cells to apply a common value and style to a union address in .NET
// Tags: union range styling Aspose.Cells .NET | WorksheetCollection.CreateUnionRange batch formatting | non‑contiguous cell range formatting C# | apply style to multiple worksheets Aspose.Cells | set common value for union range Aspose.Cells | Excel workbook batch styling Aspose.Cells

using System;
using Aspose.Cells;
using System.Drawing;

namespace UnionRangeDemo
{
    // The example creates a workbook with three worksheets, defines the non‑contiguous address "G1:G3,I1:I3", builds a style with a light‑green background and bold dark‑blue font, then loops through each worksheet to generate a UnionRange via WorksheetCollection.CreateUnionRange, assigns a common value, applies the style, and saves the file as UnionRangeBatchFormatting.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with a default worksheet
                Workbook workbook = new Workbook();

                // Add additional worksheets for demonstration
                WorksheetCollection sheets = workbook.Worksheets;

                // Add a new worksheet and set its name
                int sheet2Index = sheets.Add();               // returns the index of the new sheet
                sheets[sheet2Index].Name = "Sheet2";

                // Add another worksheet and set its name
                int sheet3Index = sheets.Add();               // returns the index of the new sheet
                sheets[sheet3Index].Name = "Sheet3";

                // Populate some sample data in the target cells of each worksheet
                foreach (Worksheet sheet in sheets)
                {
                    // Fill G1:G3 and I1:I3 with sample values
                    sheet.Cells["G1"].PutValue("G1");
                    sheet.Cells["G2"].PutValue("G2");
                    sheet.Cells["G3"].PutValue("G3");
                    sheet.Cells["I1"].PutValue("I1");
                    sheet.Cells["I2"].PutValue("I2");
                    sheet.Cells["I3"].PutValue("I3");
                }

                // Define the union address (non‑contiguous range)
                string unionAddress = "G1:G3,I1:I3";

                // Create a style to apply to the union range
                Style unionStyle = workbook.CreateStyle();
                unionStyle.ForegroundColor = Color.LightGreen;
                unionStyle.Pattern = BackgroundType.Solid;
                unionStyle.Font.Color = Color.DarkBlue;
                unionStyle.Font.IsBold = true;

                // StyleFlag indicating which style attributes to apply
                StyleFlag flag = new StyleFlag { All = true };

                // Apply the union range formatting to each worksheet in the collection
                for (int i = 0; i < sheets.Count; i++)
                {
                    // Create the union range for the current sheet
                    UnionRange unionRange = sheets.CreateUnionRange(unionAddress, i);

                    // Optionally set a common value for the whole union range
                    unionRange.Value = "Merged";

                    // Apply the prepared style to the union range
                    unionRange.ApplyStyle(unionStyle, flag);
                }

                // Save the workbook to disk
                string outputPath = "UnionRangeBatchFormatting.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
