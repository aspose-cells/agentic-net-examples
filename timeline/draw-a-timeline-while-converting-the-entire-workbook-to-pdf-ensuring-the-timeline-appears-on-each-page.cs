using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Pivot;
using Aspose.Cells.Timelines;   // Timeline classes are under this namespace

namespace TimelinePdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Populate sample data (Date, Category, Amount)
                // -----------------------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["C1"].PutValue("Amount");

                // Sample rows
                DateTime[] dates = {
                    new DateTime(2023, 1, 5),
                    new DateTime(2023, 1, 12),
                    new DateTime(2023, 2, 3),
                    new DateTime(2023, 2, 20),
                    new DateTime(2023, 3, 8),
                    new DateTime(2023, 3, 15)
                };

                string[] categories = { "Fruit", "Vegetable", "Fruit", "Beverage", "Vegetable", "Beverage" };
                double[] amounts = { 1200, 850, 950, 1300, 770, 1150 };

                for (int i = 0; i < dates.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (A2)
                    sheet.Cells[row, 0].PutValue(dates[i]);          // Date
                    sheet.Cells[row, 1].PutValue(categories[i]);    // Category
                    sheet.Cells[row, 2].PutValue(amounts[i]);       // Amount
                }

                // -----------------------------------------------------------------
                // 3. Create a PivotTable based on the data
                // -----------------------------------------------------------------
                // Define the source range (A1:C7)
                string sourceRange = "A1:C7";

                // Destination for the pivot table (E3)
                PivotTableCollection pivots = sheet.PivotTables;
                // Use the newer overload to avoid the obsolete warning
                int pivotIndex = pivots.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Date");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Optional: set a style for better appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -----------------------------------------------------------------
                // 4. Add a Timeline control linked to the pivot table
                // -----------------------------------------------------------------
                TimelineCollection timelines = sheet.Timelines;
                // Add returns the index of the newly created timeline
                int timelineIndex = timelines.Add(pivot, 0, 0, "Date");
                Timeline timeline = timelines[timelineIndex];

                // Note: Timeline size is automatically handled; explicit Width/Height
                // properties are not available in the current API version.

                // -----------------------------------------------------------------
                // 5. Ensure the timeline appears on every printed page
                // -----------------------------------------------------------------
                // Place the timeline in the top rows (rows 1‑3) and repeat those rows.
                sheet.PageSetup.PrintTitleRows = "$1:$3";

                // Optionally set the print area to include all data and the pivot table.
                sheet.PageSetup.PrintArea = "$A$1:$G$30";

                // -----------------------------------------------------------------
                // 6. Save the workbook as PDF
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // OnePagePerSheet = false ensures the whole sheet can span multiple pages.
                    OnePagePerSheet = false,
                    // Keep the original layout (no scaling)
                    Compliance = PdfCompliance.PdfA1b
                };

                string outputPdf = "TimelineDemo.pdf";
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF: {outputPdf}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}