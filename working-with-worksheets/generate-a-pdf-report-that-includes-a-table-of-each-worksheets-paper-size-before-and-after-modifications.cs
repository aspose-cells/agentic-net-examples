using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PaperSizePdfReport
{
    class SheetPaperInfo
    {
        public string SheetName { get; set; }
        public PaperSizeType Before { get; set; }
        public PaperSizeType After { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output PDF path.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: PaperSizePdfReport <inputWorkbookPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPdfPath = args[1];

            // Verify input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputPath);
                List<SheetPaperInfo> reportData = new List<SheetPaperInfo>();

                // Iterate through each worksheet to capture paper size before and after modification
                foreach (Worksheet ws in sourceWorkbook.Worksheets)
                {
                    // Capture the original paper size (default is from PageSetup)
                    PaperSizeType beforeSize = ws.PageSetup.PaperSize;

                    // Decide a new paper size for demonstration:
                    // If the current size is not A4, set to A4; otherwise set to A5.
                    PaperSizeType afterSize = beforeSize != PaperSizeType.PaperA4
                        ? PaperSizeType.PaperA4
                        : PaperSizeType.PaperA5;

                    ws.PageSetup.PaperSize = afterSize;

                    // Store the information for the report
                    reportData.Add(new SheetPaperInfo
                    {
                        SheetName = ws.Name,
                        Before = beforeSize,
                        After = afterSize
                    });
                }

                // Create a new workbook that will hold the PDF report
                Workbook reportWorkbook = new Workbook();
                Worksheet reportSheet = reportWorkbook.Worksheets[0];
                reportSheet.Name = "PaperSizeReport";

                // Write table headers
                reportSheet.Cells["A1"].PutValue("Worksheet");
                reportSheet.Cells["B1"].PutValue("Paper Size (Before)");
                reportSheet.Cells["C1"].PutValue("Paper Size (After)");

                // Populate rows with data
                int currentRow = 1; // zero‑based index; row 1 is the second row in the sheet
                foreach (var info in reportData)
                {
                    reportSheet.Cells[currentRow, 0].PutValue(info.SheetName);
                    reportSheet.Cells[currentRow, 1].PutValue(info.Before.ToString());
                    reportSheet.Cells[currentRow, 2].PutValue(info.After.ToString());
                    currentRow++;
                }

                // Optional: Auto‑fit columns for better appearance
                reportSheet.AutoFitColumns();

                // Save the report workbook as PDF
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true // Ensure the whole table fits on a single PDF page
                };

                reportWorkbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF report generated successfully at \"{outputPdfPath}\".");
                Console.WriteLine("Report contents:");
                foreach (var info in reportData)
                {
                    Console.WriteLine($"{info.SheetName}: {info.Before} -> {info.After}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}