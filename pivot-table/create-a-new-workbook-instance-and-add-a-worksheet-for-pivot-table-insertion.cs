// Title: Create a new workbook, add a data worksheet, and place a pivot table on a separate sheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create workbook and add a data worksheet for pivot tables | How to add a pivot table on a different sheet with Aspose.Cells .NET | Set pivot table source range and destination cell using Aspose.Cells C# | Refresh pivot cache and calculate pivot data programmatically in Aspose.Cells | Apply a built‑in pivot table style in a C# Aspose.Cells workbook
// Tags: create workbook with additional worksheet Aspose.Cells | populate source worksheet for pivot table Aspose.Cells | insert pivot table on separate worksheet Aspose.Cells | configure pivot rows, columns, and data fields Aspose.Cells | apply built‑in pivot table style Aspose.Cells | refresh pivot cache and calculate data Aspose.Cells | save workbook as .xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The example creates a new Workbook, adds a worksheet named "PivotData" and fills it with Category, Year, and Amount columns. It then adds a second worksheet called "PivotReport" and inserts a pivot table named "SalesPivot" using the source range A1:C7, positioning it at cell E5. The pivot is configured with Category as rows, Year as columns, and summed Amount as data, styled with a built‑in medium style, refreshed, calculated, and finally saved as PivotTableDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (contains default Sheet1).
                Workbook workbook = new Workbook();

                // 2. Add a worksheet to hold source data for the pivot table.
                int dataSheetIndex = workbook.Worksheets.Add();
                Worksheet dataSheet = workbook.Worksheets[dataSheetIndex];
                dataSheet.Name = "PivotData";

                // 3. Populate the data worksheet.
                Cells cells = dataSheet.Cells;
                cells[0, 0].Value = "Category";
                cells[0, 1].Value = "Year";
                cells[0, 2].Value = "Amount";

                string[] categories = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                double[] amounts = { 120, 150, 180, 130, 160, 190 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].Value = categories[i];
                    cells[i + 1, 1].Value = years[i];
                    cells[i + 1, 2].Value = amounts[i];
                }

                // 4. Add a worksheet to host the pivot table.
                int pivotSheetIndex = workbook.Worksheets.Add();
                Worksheet pivotSheet = workbook.Worksheets[pivotSheetIndex];
                pivotSheet.Name = "PivotReport";

                // 5. Create the pivot table (source range A1:C7, placed at E5).
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add("=PivotData!A1:C7", "E5", "SalesPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // 6. Configure fields: rows = Category, columns = Year, data = Amount (sum).
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 7. Apply a built‑in style.
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // 8. Refresh cache (new API) and calculate the pivot data.
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // 9. Save the workbook.
                string outputPath = "PivotTableDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
