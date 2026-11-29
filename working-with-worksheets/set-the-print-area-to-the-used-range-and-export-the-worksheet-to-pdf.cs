// Title: Set the print area to the used range and export a worksheet to a single-page PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set print area to used range | Export Aspose.Cells worksheet to single-page PDF | Aspose.Cells PageSetup.PrintArea example in .NET | Save workbook as PDF/A-1b with Aspose.Cells | Determine max data row and column Aspose.Cells C#
// Tags: set print area used range Aspose.Cells | worksheet page setup print area C# | save workbook as PDF Aspose.Cells | PdfSaveOptions OnePagePerSheet Aspose.Cells | PDF/A-1b compliance Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SetPrintAreaAndExportPdf
{
    // The example creates a workbook, fills cells A1:D10, calculates the used range via MaxDataRow/MaxDataColumn, sets Worksheet.PageSetup.PrintArea to that range, configures PdfSaveOptions with OnePagePerSheet=true and PDF/A-1b compliance, and saves the workbook as a single-page PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill some data into the worksheet (A1 to D10 as an example)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // -----------------------------------------------------------------
                // 2. Determine the used range of the worksheet.
                // -----------------------------------------------------------------
                // MaxDataRow/MaxDataColumn give the last cell that contains data.
                int maxRow = sheet.Cells.MaxDataRow;       // zero‑based index
                int maxCol = sheet.Cells.MaxDataColumn;   // zero‑based index

                // Build the address string for the print area, e.g. "A1:D10"
                string firstCellName = sheet.Cells[0, 0].Name;                     // "A1"
                string lastCellName  = sheet.Cells[maxRow, maxCol].Name;           // e.g. "D10"
                string printArea = $"{firstCellName}:{lastCellName}";

                // -----------------------------------------------------------------
                // 3. Set the print area to the used range.
                // -----------------------------------------------------------------
                sheet.PageSetup.PrintArea = printArea;
                Console.WriteLine($"Print area set to: {printArea}");

                // -----------------------------------------------------------------
                // 4. Export the worksheet (or the whole workbook) to PDF.
                // -----------------------------------------------------------------
                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Fit the whole used range onto a single PDF page.
                    OnePagePerSheet = true,
                    // Set compliance to PDF/A‑1b (optional).
                    Compliance = PdfCompliance.PdfA1b
                };

                // Define output file path.
                string outputPath = "UsedRangePrintArea.pdf";

                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved to PDF at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log any exception details.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
