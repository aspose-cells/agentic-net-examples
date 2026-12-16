// Title: Export an Excel workbook to HTML with merged cells rendered as colspan/rowspan using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export Excel to HTML preserving merged cells | Save .xlsx as HTML with colspan and rowspan using Aspose.Cells | Convert Excel workbook to HTML while keeping merged ranges in C# | How to retain merged cells in HTML output with Aspose.Cells HTMLSaveOptions | Export Excel to HTML with gridlines and base64 images in .NET | Generate HTML from Excel that includes merged cells using Aspose.Cells
// Tags: Aspose.Cells HTMLSaveOptions merged cells | C# Excel to HTML conversion | HTML colspan rowspan from Excel | base64 image embedding Aspose.Cells HTML export | gridlines rendering Aspose.Cells HTML output | merged range handling in HTML export

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an existing .xlsx file or creates one with a merged A2:B3 range, applies thin borders, configures HtmlSaveOptions to include gridlines and embed images as Base64, and saves the workbook as HTML. Aspose.Cells automatically generates appropriate colspan and rowspan attributes so merged cells appear correctly in the HTML output.
class Program
{
    static void Main()
    {
        string inputPath = "input.xlsx";
        string outputPath = "output.html";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample one.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with merged cells.");
                workbook = CreateSampleWorkbook();
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            // Configure HTML save options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportGridLines = true,               // Show grid lines.
                ExportActiveWorksheetOnly = true,     // Export only the first worksheet.
                ExportImagesAsBase64 = true           // Embed images as Base64.
                // ExportMergedCells property is not required in recent versions; merged cells are handled automatically.
            };

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as HTML.
            workbook.Save(outputPath, htmlOptions);
            Console.WriteLine($"Workbook successfully exported to HTML at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the export process:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells cells = ws.Cells;

        // Header row
        cells["A1"].PutValue("Header 1");
        cells["B1"].PutValue("Header 2");
        cells["C1"].PutValue("Header 3");

        // Merge A2:B3 (rows 2‑3, columns A‑B)
        cells["A2"].PutValue("Merged Cell A2:B3");
        ws.Cells.Merge(1, 0, 2, 2); // firstRow, firstColumn, totalRows, totalColumns

        // Additional data to show surrounding cells
        cells["C2"].PutValue("C2");
        cells["C3"].PutValue("C3");
        cells["A4"].PutValue("A4");
        cells["B4"].PutValue("B4");
        cells["C4"].PutValue("C4");

        // Apply thin borders so gridlines are visible in the HTML output
        Style borderStyle = wb.CreateStyle();
        borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;

        StyleFlag flag = new StyleFlag { All = true };
        ws.Cells.ApplyStyle(borderStyle, flag);

        return wb;
    }
}
