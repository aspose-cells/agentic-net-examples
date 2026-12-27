using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfSizeComparison
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Replace with an existing file or generate one programmatically.
            string inputExcelPath = "SampleData.xlsx";

            // Ensure the sample workbook exists; if not, create a workbook with many columns to demonstrate paging.
            if (!File.Exists(inputExcelPath))
            {
                CreateSampleWorkbook(inputExcelPath);
                Console.WriteLine($"Created sample workbook at '{inputExcelPath}'.");
            }

            // Output PDF file names
            string defaultPdfPath = "DefaultExport.pdf";
            string allColumnsOnePagePdfPath = "AllColumnsOnePagePerSheet.pdf";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // ---------- Default export (AllColumnsInOnePagePerSheet = false) ----------
                PdfSaveOptions defaultOptions = new PdfSaveOptions
                {
                    // Ensure the property is explicitly set to false for clarity
                    AllColumnsInOnePagePerSheet = false,
                    OnePagePerSheet = false // default behavior
                };

                workbook.Save(defaultPdfPath, defaultOptions);
                Console.WriteLine($"Saved default PDF to '{defaultPdfPath}'.");

                // ---------- Export with AllColumnsInOnePagePerSheet = true ----------
                PdfSaveOptions allColumnsOptions = new PdfSaveOptions
                {
                    AllColumnsInOnePagePerSheet = true,
                    OnePagePerSheet = false // keep other paging behavior unchanged
                };

                workbook.Save(allColumnsOnePagePdfPath, allColumnsOptions);
                Console.WriteLine($"Saved PDF with AllColumnsInOnePagePerSheet to '{allColumnsOnePagePdfPath}'.");

                // ---------- Compare file sizes ----------
                long defaultSize = new FileInfo(defaultPdfPath).Length;
                long allColumnsSize = new FileInfo(allColumnsOnePagePdfPath).Length;

                Console.WriteLine();
                Console.WriteLine("PDF Size Comparison (bytes):");
                Console.WriteLine($"  Default export                : {defaultSize:N0}");
                Console.WriteLine($"  AllColumnsInOnePagePerSheet   : {allColumnsSize:N0}");

                long diff = allColumnsSize - defaultSize;
                string diffSign = diff >= 0 ? "+" : "-";
                Console.WriteLine($"  Difference (AllColumns - Default): {diffSign}{Math.Abs(diff):N0} bytes");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a sample workbook with many columns and rows to trigger multi‑page PDF output.
        /// </summary>
        /// <param name="filePath">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate header row
            for (int col = 0; col < 30; col++)
            {
                ws.Cells[0, col].PutValue($"Header {col + 1}");
            }

            // Populate data rows
            for (int row = 1; row <= 100; row++)
            {
                for (int col = 0; col < 30; col++)
                {
                    ws.Cells[row, col].PutValue($"R{row}C{col + 1}");
                }
            }

            // Apply a simple style to make the PDF a bit richer
            Style style = wb.CreateStyle();
            style.Font.Size = 10;
            style.Font.Name = "Arial";
            ws.Cells.Rows[0].ApplyStyle(style, new StyleFlag { Font = true });

            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}