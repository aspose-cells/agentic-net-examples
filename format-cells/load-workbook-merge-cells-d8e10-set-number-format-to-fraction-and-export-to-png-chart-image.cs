// Title: How to merge cells D8:E10, apply a fraction number format, and export the worksheet as a PNG image using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# merge a range and set custom fraction format before rendering to PNG | Render an Excel sheet to PNG with merged cells and fraction style using Aspose.Cells .NET | C# code to apply "# ?/?" number format to merged cells and save as PNG image with Aspose.Cells | Export a specific worksheet page to PNG after merging D8:E10 in Aspose.Cells | Create a fraction‑formatted merged cell and generate a PNG chart image with Aspose.Cells for .NET
// Tags: merge range D8:E10 Aspose.Cells | custom fraction format style Aspose.Cells | SheetRender PNG image export | apply style to merged range Aspose.Cells | render worksheet page as PNG

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads or creates an Excel workbook, merges the range D8:E10, applies a custom fraction number format ("# ?/?") to the merged cells, inserts a sample value, and then renders the first worksheet page to a PNG image using SheetRender. It also saves the modified workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Paths – adjust as needed
            string workbookPath = "input.xlsx";
            string outputImagePath = "merged_fraction.png";

            // Load or create a workbook
            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
            }
            else
            {
                // Create a simple workbook with some data if the file does not exist
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sheet1";

                // Populate a few cells so the sheet is not empty
                ws.Cells["A1"].PutValue("Sample");
                ws.Cells["B2"].PutValue(123.456);
            }

            // -------------------------------------------------
            // 1. Merge cells D8:E10 (zero‑based indexes: row 7, column 3)
            // -------------------------------------------------
            Worksheet worksheet = workbook.Worksheets[0];
            // Merge the range D8:E10 (3 rows, 2 columns)
            worksheet.Cells.Merge(7, 3, 3, 2);

            // -------------------------------------------------
            // 2. Set number format of the merged range to a fraction
            // -------------------------------------------------
            // Create a style with a custom fraction format (e.g. "# ?/?")
            Style fractionStyle = workbook.CreateStyle();
            fractionStyle.Custom = "# ?/?";

            // Apply the style to the merged range
            Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange("D8:E10");
            mergedRange.ApplyStyle(fractionStyle, new StyleFlag { NumberFormat = true });

            // Optionally put a numeric value into the merged cell to see the format
            worksheet.Cells["D8"].PutValue(2.75); // will appear as 2 3/4

            // -------------------------------------------------
            // 3. Export the worksheet (first page) to a PNG image
            // -------------------------------------------------
            // Configure image options – PNG format
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true // render the whole sheet on a single image
            };

            // Render the worksheet
            SheetRender sheetRender = new SheetRender(worksheet, imgOptions);
            Console.WriteLine($"Worksheet will be rendered to {outputImagePath} (pages: {sheetRender.PageCount})");

            // Render the first (and only) page to a file
            sheetRender.ToImage(0, outputImagePath);

            // Save the modified workbook (optional, to see the merge/format in Excel)
            string modifiedWorkbookPath = "modified.xlsx";
            workbook.Save(modifiedWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to {modifiedWorkbookPath}");
            Console.WriteLine("Processing completed successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
