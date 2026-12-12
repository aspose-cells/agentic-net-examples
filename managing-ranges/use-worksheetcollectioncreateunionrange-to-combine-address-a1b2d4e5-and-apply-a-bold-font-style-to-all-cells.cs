// Title: How to create a non‑contiguous union range (A1:B2, D4:E5) and apply a bold font style with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create union range from multiple addresses and set bold font | apply bold style to non‑adjacent cells using WorksheetCollection.CreateUnionRange | C# example for styling A1:B2 and D4:E5 with bold font in Aspose.Cells | how to use StyleFlag FontBold with a union range in Aspose.Cells | save workbook after applying bold style to union range Aspose.Cells C#
// Tags: union range styling Aspose.Cells C# | WorksheetCollection.CreateUnionRange usage | StyleFlag bold attribute | noncontiguous cell formatting Aspose.Cells | save workbook as xlsx Aspose.Cells | Style object bold property Aspose.Cells

using System;
using Aspose.Cells;
using System.Drawing;

namespace UnionRangeBoldStyleDemo
{
    // The example creates a workbook, defines a union range covering A1:B2 and D4:E5 on the first worksheet using WorksheetCollection.CreateUnionRange, builds a Style with a bold font, configures a StyleFlag to apply only the bold attribute, applies the style to the entire union range, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Ensure there is at least one worksheet (default workbook already has one)
                WorksheetCollection worksheets = workbook.Worksheets;
                int sheetIndex = 0; // using the first worksheet

                // Create a union range from the specified address
                // Address includes two separate blocks: A1:B2 and D4:E5
                UnionRange unionRange = worksheets.CreateUnionRange("A1:B2,D4:E5", sheetIndex);

                // Optional: set a sample value to demonstrate the range (not required for styling)
                unionRange.Value = "Sample";

                // Create a style with bold font
                Style boldStyle = workbook.CreateStyle();
                boldStyle.Font.IsBold = true;

                // Define which style attributes to apply (only font bold in this case)
                StyleFlag styleFlag = new StyleFlag
                {
                    FontBold = true
                };

                // Apply the style to the entire union range
                unionRange.ApplyStyle(boldStyle, styleFlag);

                // Save the workbook to a file
                string outputPath = "UnionRangeBoldStyleDemo.xlsx";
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
