using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook (or load an existing one)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // -----------------------------------------------------------------
            // 2. Populate some sample data so the frozen panes are visible
            // -----------------------------------------------------------------
            Cells cells = sheet.Cells;

            // Fill header rows (first two rows) and header columns (first two columns)
            for (int row = 0; row < 30; row++)
            {
                for (int col = 0; col < 15; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // -----------------------------------------------------------------
            // 3. Freeze panes – keep the top two rows and left two columns visible
            // -----------------------------------------------------------------
            // Freeze at cell C3 (row index 2, column index 2) with 2 rows and 2 columns frozen
            sheet.FreezePanes("C3", 2, 2);
            // Alternative overload:
            // sheet.FreezePanes(2, 2, 2, 2);

            // -----------------------------------------------------------------
            // 4. Export the worksheet to HTML preserving the frozen panes
            // -----------------------------------------------------------------
            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Embed images as base‑64 strings to keep a single HTML file
                ExportImagesAsBase64 = true
                // If you prefer external image files, set ExportImagesAsBase64 = false
                // and specify ImageFolder = "HtmlImages";
            };

            // Define output path
            string outputHtml = Path.Combine(Environment.CurrentDirectory, "FrozenPaneDemo.html");

            // Ensure the output directory exists
            string? outputDir = Path.GetDirectoryName(outputHtml);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as HTML
            workbook.Save(outputHtml, htmlOptions);

            Console.WriteLine("Workbook successfully saved as HTML with frozen panes:");
            Console.WriteLine(outputHtml);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}