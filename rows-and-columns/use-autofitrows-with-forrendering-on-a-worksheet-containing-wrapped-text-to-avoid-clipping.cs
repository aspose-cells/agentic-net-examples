// Title: AutoFitRows with ForRendering option to preserve wrapped text when rendering an Excel worksheet to PNG using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells AutoFitRows ForRendering to keep wrapped cell text from being cut off in PNG export | How to adjust row heights for wrapped text when rendering an Excel sheet to an image with Aspose.Cells | Using AutoFitWrappedTextType Paragraph to prevent text clipping during Excel to PNG conversion in .NET | Set maximum row height in AutoFitterOptions to avoid overly tall rows while rendering with Aspose.Cells | Render worksheet with multi‑line cells without clipping using Aspose.Cells rendering options
// Tags: AutoFitRows rendering mode | Paragraph AutoFitWrappedTextType | row height auto‑fit for wrapped cells | Excel worksheet PNG export Aspose.Cells | AutoFitterOptions maximum row height

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AutoFitRowsForRenderingDemo
{
    // The example creates a workbook, narrows column A, inserts long wrapped text and a cell with explicit line breaks, enables text wrapping, configures AutoFitterOptions with ForRendering=true, AutoFitWrappedTextType=Paragraph and a MaxRowHeight, applies sheet.AutoFitRows(options), saves the file as XLSX, and renders the first worksheet to a PNG image, demonstrating how to prevent wrapped text clipping during rendering.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare output directory
                string outputDir = Path.Combine(Environment.CurrentDirectory, "output");
                Directory.CreateDirectory(outputDir);

                // Paths for the generated files
                string workbookPath = Path.Combine(outputDir, "AutoFitRowsForRendering.xlsx");
                string imagePath = Path.Combine(outputDir, "Sheet1.png");

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Set a narrow column width to force text wrapping
                sheet.Cells.SetColumnWidth(0, 15); // Column A

                // Insert a long text with line breaks and enable wrap text
                Cell cell = sheet.Cells["A1"];
                cell.PutValue("This is a very long piece of text that should wrap within the cell. " +
                              "It contains multiple sentences to demonstrate how AutoFitRows works " +
                              "when the ForRendering option is used to avoid clipping of wrapped text.");
                Style style = cell.GetStyle();
                style.IsTextWrapped = true;
                cell.SetStyle(style);

                // Also add a second cell with explicit line breaks
                Cell cell2 = sheet.Cells["A3"];
                cell2.PutValue("Line 1\nLine 2\nLine 3\nLine 4\nLine 5");
                Style style2 = cell2.GetStyle();
                style2.IsTextWrapped = true;
                cell2.SetStyle(style2);

                // Configure AutoFitterOptions for rendering
                AutoFitterOptions options = new AutoFitterOptions
                {
                    // Indicates that the autofit is performed for rendering purposes
                    ForRendering = true,

                    // Use paragraph mode for wrapped text to consider each line as a paragraph
                    AutoFitWrappedTextType = AutoFitWrappedTextType.Paragraph,

                    // Optional: set a reasonable maximum row height to avoid excessively tall rows
                    MaxRowHeight = 200
                };

                // Apply AutoFitRows with the rendering options
                sheet.AutoFitRows(options);

                // Save the workbook to verify the row heights
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {workbookPath}");

                // Render the worksheet to an image to visually confirm no clipping
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions(); // defaults render to PNG

                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                sheetRender.ToImage(0, imagePath);
                Console.WriteLine($"Worksheet rendered to image: {imagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
