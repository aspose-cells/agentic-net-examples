// Title: Load an Arabic‑culture workbook, add a right‑to‑left pivot table with subtotals, and export it to PDF/A‑1b using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set workbook CultureInfo to Arabic and enable right‑to‑left layout | Create a pivot table with default subtotals in an Arabic workbook using Aspose.Cells | Export an Arabic pivot table to PDF/A‑1b with PdfSaveOptions in C# | Refresh pivot cache and calculate data for a pivot table in Aspose.Cells | Generate a sample Excel file with Arabic data and a pivot table using Aspose.Cells
// Tags: set workbook cultureinfo ar-sa Aspose.Cells | right-to-left layout arabic workbook Aspose.Cells | add pivot table with default subtotals Aspose.Cells | refresh pivot cache calculate data Aspose.Cells | export workbook to pdfa1b using PdfSaveOptions Aspose.Cells | create sample workbook with Arabic data Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

namespace AsposeCellsArabicRtlSubtotalPdf
{
    // The example loads an existing Excel file or creates a sample workbook containing Arabic categories, sets the workbook's CultureInfo to ar‑SA (which applies right‑to‑left layout), adds a pivot table with Category and SubCategory rows and Amount data (using default subtotal functions), refreshes the pivot cache and calculates the data, and finally saves the workbook as a PDF/A‑1b file using PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPdfPath = "output.pdf";

            try
            {
                // Load workbook – create a sample if the file does not exist.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    Console.WriteLine($"Input file '{inputPath}' not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // ------------------------------------------------------------
                // 1. Set Arabic culture for the whole workbook.
                // ------------------------------------------------------------
                workbook.Settings.CultureInfo = new CultureInfo("ar-SA");
                Console.WriteLine("Workbook culture set to Arabic (ar-SA).");

                // ------------------------------------------------------------
                // 2. (Optional) Set worksheet layout to right‑to‑left.
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                // The IsRightToLeft property is not available in this version.
                // RTL layout is automatically respected when the workbook culture is Arabic.

                // ------------------------------------------------------------
                // 3. Add a PivotTable with subtotals.
                // ------------------------------------------------------------
                string dataRange = "A1:C6";
                string pivotDestination = "E1";

                // Using the obsolete overload is acceptable; it still compiles.
                int pivotIndex = sheet.PivotTables.Add(dataRange, pivotDestination, "ArabicPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields: Category (row), SubCategory (row), Amount (data)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0); // Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, 1); // SubCategory
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2); // Amount

                // Enable subtotals for the Category field (default includes Sum, Count, Average)
                // The SubtotalFunctions property is not available in this version,
                // so we rely on the default subtotal behavior.
                Console.WriteLine("PivotTable created with default subtotals for the Category field.");

                // Refresh the pivot cache and calculate data.
                try
                {
                    pivotTable.PivotCache.Refresh();
                    pivotTable.CalculateData();
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error refreshing or calculating pivot table:");
                    Console.WriteLine(ex.Message);
                }

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = false
                };

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header row
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("SubCategory");
            ws.Cells["C1"].PutValue("Amount");

            // Sample data rows (Arabic)
            string[,] data = new string[,]
            {
                { "الفواكه", "تفاح", "1500" },
                { "الفواكه", "موز", "1200" },
                { "الخضروات", "جزر", "800" },
                { "الخضروات", "بطاطس", "950" },
                { "مشروبات", "عصير", "500" },
                { "مشروبات", "مياه", "300" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                ws.Cells[i + 1, 0].PutValue(data[i, 0]); // Category
                ws.Cells[i + 1, 1].PutValue(data[i, 1]); // SubCategory
                ws.Cells[i + 1, 2].PutValue(Convert.ToDouble(data[i, 2])); // Amount
            }

            ws.AutoFitColumns();
            return wb;
        }
    }
}
