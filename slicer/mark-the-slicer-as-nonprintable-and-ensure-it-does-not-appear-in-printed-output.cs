using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;
using Aspose.Cells.Rendering;
using Aspose.Cells.Tables;

namespace SlicerNonPrintableDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output file names
                const string excelOutput = "SlicerNonPrintableDemo.xlsx";
                const string pdfOutput = "SlicerNonPrintableDemo.pdf";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data
                // ------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Amount");
                worksheet.Cells["A2"].PutValue("Food");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["A3"].PutValue("Food");
                worksheet.Cells["B3"].PutValue(80);
                worksheet.Cells["A4"].PutValue("Drink");
                worksheet.Cells["B4"].PutValue(150);
                worksheet.Cells["A5"].PutValue("Drink");
                worksheet.Cells["B5"].PutValue(70);

                // ------------------------------------------------------------
                // 2. Convert the range into a Table (ListObject)
                // ------------------------------------------------------------
                int tableIndex = worksheet.ListObjects.Add(0, 0, 4, 1, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                // Set a display name for the table
                table.DisplayName = "SalesTable";

                // ------------------------------------------------------------
                // 3. Add a PivotTable based on the Table
                // ------------------------------------------------------------
                PivotTableCollection pivots = worksheet.PivotTables;
                int pivotIdx = pivots.Add("=SalesTable", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Add a Slicer linked to the Table
                // ------------------------------------------------------------
                int slicerIdx = worksheet.Slicers.Add(table, table.ListColumns[0], "G1");
                Slicer slicer = worksheet.Slicers[slicerIdx];
                slicer.Name = "CategorySlicer";

                // ------------------------------------------------------------
                // 5. Mark the slicer as non‑printable
                // ------------------------------------------------------------
                // Use the IsPrintable property (IsPrint is obsolete and removed)
                slicer.IsPrintable = false;

                // ------------------------------------------------------------
                // 6. Save the workbook as Excel
                // ------------------------------------------------------------
                workbook.Save(excelOutput, SaveFormat.Xlsx);
                Console.WriteLine($"Excel file saved to {excelOutput}");

                // ------------------------------------------------------------
                // 7. Save the workbook as PDF – the slicer will be omitted
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };
                workbook.Save(pdfOutput, pdfOptions);
                Console.WriteLine($"PDF file saved to {pdfOutput}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}