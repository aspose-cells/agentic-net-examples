// Title: Export multiple pivot tables from an Excel workbook to a single PDF using Aspose.Cells for .NET
// Common Searches: c# aspnet export workbook containing several pivot tables to one pdf with Aspose.Cells | how to preserve each pivot table layout when converting Excel to PDF using Aspose.Cells | Aspose.Cells PdfSaveOptions settings for exporting multiple sheets with pivot tables to a single PDF | export pivot tables from different worksheets to a combined PDF in C# | generate PDF/A-1b from an Excel workbook that has pivot tables using Aspose.Cells
// Tags: export workbook to PDF Aspose.Cells | multiple pivot tables PDF conversion | PdfSaveOptions OnePagePerSheet false | preserve pivot table layout in PDF | generate PDF/A-1b from Excel using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Pivot;

namespace ExportPivotTablesToPdf
{
    // The sample creates or loads an Excel workbook with two pivot tables on separate worksheets, recalculates formulas, configures PdfSaveOptions (disabling OnePagePerSheet and using PDF/A‑1b compliance), and saves the entire workbook—preserving each pivot table’s layout—to a single combined PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PDF
            string inputPath = "PivotTablesWorkbook.xlsx";
            string outputPath = "PivotTablesCombined.pdf";

            // Create a sample workbook with pivot tables if it does not exist
            if (!File.Exists(inputPath))
            {
                try
                {
                    CreateSampleWorkbookWithPivotTables(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // Load the workbook safely
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Recalculate formulas to ensure pivot tables are up‑to‑date
            workbook.CalculateFormula();

            // Configure PDF save options (only supported properties)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = false,
                Compliance = PdfCompliance.PdfA1b
            };

            // Export the entire workbook to a single PDF file
            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully exported to PDF: '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF export: {ex.Message}");
            }
        }

        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithPivotTables(string filePath)
        {
            // Initialize a new workbook and clear default sheets
            Workbook wb = new Workbook();
            wb.Worksheets.Clear();

            // Add worksheets
            Worksheet wsData1 = wb.Worksheets.Add("Data1");
            Worksheet wsData2 = wb.Worksheets.Add("Data2");
            Worksheet wsPivot1 = wb.Worksheets.Add("Pivot1");
            Worksheet wsPivot2 = wb.Worksheets.Add("Pivot2");

            // Populate first data sheet
            wsData1.Cells["A1"].PutValue("Category");
            wsData1.Cells["B1"].PutValue("Product");
            wsData1.Cells["C1"].PutValue("Quantity");
            wsData1.Cells["A2"].PutValue("Fruit");
            wsData1.Cells["B2"].PutValue("Apple");
            wsData1.Cells["C2"].PutValue(120);
            wsData1.Cells["A3"].PutValue("Fruit");
            wsData1.Cells["B3"].PutValue("Banana");
            wsData1.Cells["C3"].PutValue(150);
            wsData1.Cells["A4"].PutValue("Vegetable");
            wsData1.Cells["B4"].PutValue("Carrot");
            wsData1.Cells["C4"].PutValue(80);
            wsData1.Cells["A5"].PutValue("Vegetable");
            wsData1.Cells["B5"].PutValue("Tomato");
            wsData1.Cells["C5"].PutValue(95);

            // Populate second data sheet
            wsData2.Cells["A1"].PutValue("Region");
            wsData2.Cells["B1"].PutValue("Sales");
            wsData2.Cells["A2"].PutValue("North");
            wsData2.Cells["B2"].PutValue(5000);
            wsData2.Cells["A3"].PutValue("South");
            wsData2.Cells["B3"].PutValue(4300);
            wsData2.Cells["A4"].PutValue("East");
            wsData2.Cells["B4"].PutValue(3900);
            wsData2.Cells["A5"].PutValue("West");
            wsData2.Cells["B5"].PutValue(4700);

            // Create first pivot table on wsPivot1 based on wsData1
            int pivotIndex1 = wsPivot1.PivotTables.Add("A1:C5", "A3", "PivotTable1");
            PivotTable pivotTable1 = wsPivot1.PivotTables[pivotIndex1];
            pivotTable1.AddFieldToArea(PivotFieldType.Row, 0);      // Category
            pivotTable1.AddFieldToArea(PivotFieldType.Column, 1);   // Product
            pivotTable1.AddFieldToArea(PivotFieldType.Data, 2);     // Quantity
            pivotTable1.RefreshData();
            pivotTable1.CalculateData();

            // Create second pivot table on wsPivot2 based on wsData2
            int pivotIndex2 = wsPivot2.PivotTables.Add("A1:B5", "A3", "PivotTable2");
            PivotTable pivotTable2 = wsPivot2.PivotTables[pivotIndex2];
            pivotTable2.AddFieldToArea(PivotFieldType.Row, 0);      // Region
            pivotTable2.AddFieldToArea(PivotFieldType.Data, 1);     // Sales
            pivotTable2.RefreshData();
            pivotTable2.CalculateData();

            // Adjust column widths for better PDF appearance
            wsPivot1.AutoFitColumns();
            wsPivot2.AutoFitColumns();

            // Save the workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
