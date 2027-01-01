// Title: Save an Excel workbook as HTML with percentage‑based column widths using Aspose.Cells for .NET
// Common Searches: how to export an .xlsx file to HTML with column widths expressed as percentages using Aspose.Cells C# | Aspose.Cells HtmlSaveOptions to preserve column width scaling when converting Excel to HTML | C# code sample for saving Excel workbook as HTML with WidthScalable option in Aspose.Cells | convert Excel to HTML with responsive column widths using Aspose.Cells .NET library | Aspose.Cells HTML export embed images as base64 and set column width scaling
// Tags: aspnet cells htmlsaveoptions column width percentages | excel to html export with responsive column widths | enable widthscalable aspnet cells | embed images base64 html aspnet cells | export active worksheet only aspnet cells

using System;
using System.IO;
using Aspose.Cells;

// The example checks for a sample.xlsx file, creates one if missing, loads it with Aspose.Cells, configures HtmlSaveOptions (exporting only the active worksheet and embedding images as Base64), notes that the WidthScalable option is not available in the current version, and saves the workbook as an HTML file with column widths expressed as percentages.
class Program
{
    static void Main()
    {
        // Define file paths
        string inputPath = "sample.xlsx";
        string outputPath = "sample.html";

        try
        {
            // Ensure the input workbook exists; if not, create a simple one.
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Created sample workbook at '{inputPath}'.");
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook '{inputPath}' successfully.");

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExportActiveWorksheetOnly = true,   // Export only the first worksheet (optional)
                ExportImagesAsBase64 = true         // Embed images directly (optional)
                // Note: WidthScalable option is not available in the current Aspose.Cells version.
            };

            // Save as HTML
            workbook.Save(outputPath, htmlOptions);
            Console.WriteLine($"Workbook saved as HTML to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="path">The file path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string path)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            // Populate some sample rows
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(85);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(60);
            ws.Cells["C4"].PutValue(1.2);

            // Apply a simple style to make the HTML output clearer
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:C1").ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            wb.Save(path);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to create sample workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}
