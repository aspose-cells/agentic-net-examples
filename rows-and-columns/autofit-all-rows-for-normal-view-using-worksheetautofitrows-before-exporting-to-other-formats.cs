// Title: Auto‑fit rows in all worksheets (normal view) with Worksheet.AutoFitRows and export the workbook to PDF, CSV, and PNG using Aspose.Cells for .NET
// Common Searches: c# asp.net auto‑fit rows in every sheet before saving as PDF with Aspose.Cells | how to apply Worksheet.AutoFitRows to all worksheets and then export to CSV using Aspose.Cells | render the first worksheet as a PNG image after auto‑fitting rows with Aspose.Cells .NET | batch adjust row heights in normal view and convert Excel to PDF, CSV, PNG with Aspose.Cells | auto‑fit rows across a workbook and preserve the original XLSX file using Aspose.Cells
// Tags: Worksheet.AutoFitRows across workbook | PDF conversion after row auto‑fit Aspose.Cells | CSV export of first worksheet Aspose.Cells | PNG rendering of sheet with ImageOrPrintOptions | batch row height adjustment Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;   // Required for ImageOrPrintOptions and SheetRender

// The example loads an Excel file, iterates through each worksheet calling Worksheet.AutoFitRows to adjust row heights in normal view, saves the updated workbook, then exports the workbook to PDF and CSV formats and renders the first sheet as a PNG image using ImageOrPrintOptions and SheetRender.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input Excel file path.
        string inputPath = args.Length > 0
            ? args[0]
            : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Sample.xlsx");

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file not found -> {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Auto‑fit all rows in every worksheet (normal view).
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.AutoFitRows(); // fits all rows.
            }

            // Save the workbook back to its original format (overwrites the source file).
            workbook.Save(inputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Rows auto‑fitted and workbook saved: {inputPath}");

            // Prepare output directory and base file name for exported formats.
            string outputDir = Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory;
            Directory.CreateDirectory(outputDir); // ensure the directory exists
            string baseName = Path.GetFileNameWithoutExtension(inputPath);

            // Export to PDF.
            string pdfPath = Path.Combine(outputDir, $"{baseName}.pdf");
            workbook.Save(pdfPath, SaveFormat.Pdf);
            Console.WriteLine($"Exported to PDF: {pdfPath}");

            // Export to CSV (only the first worksheet is written to CSV).
            string csvPath = Path.Combine(outputDir, $"{baseName}.csv");
            workbook.Save(csvPath, SaveFormat.Csv);
            Console.WriteLine($"Exported to CSV: {csvPath}");

            // Export the first worksheet as a PNG image.
            string pngPath = Path.Combine(outputDir, $"{baseName}.png");
            var imgOptions = new ImageOrPrintOptions
            {
                // Default image format is PNG; explicit setting omitted to avoid missing API.
                OnePagePerSheet = true
            };
            var renderer = new SheetRender(workbook.Worksheets[0], imgOptions);
            renderer.ToImage(0, pngPath);
            Console.WriteLine($"Exported first sheet to PNG: {pngPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
