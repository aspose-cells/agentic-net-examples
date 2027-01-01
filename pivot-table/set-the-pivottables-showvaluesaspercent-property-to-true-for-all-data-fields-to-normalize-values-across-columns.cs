// Title: Set PivotTable data fields to display values as column percentage in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to show pivot table data as percentage of column total | C# set ShowValuesAs for all data fields in an Aspose.Cells pivot table | display pivot table values as percent of column using Aspose.Cells .NET | Aspose.Cells pivot table percentage of column for multiple data fields C# example | convert pivot table sales figures to column percentages with Aspose.Cells
// Tags: Aspose.Cells PivotTable ShowValuesAs PercentageOfColumn | C# set pivot data fields to column percentage | Aspose.Cells normalize pivot column totals | PivotTable data field display format percent .NET | Refresh pivot cache after ShowValuesAs in Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotShowValuesAsPercent
{
    // The example creates a workbook, fills it with sample sales data, adds a PivotTable, assigns row, column, and data fields, then iterates over each data field to set its ShowValuesAs format to PercentageOfColumn, refreshes the pivot cache, calculates the data, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Region");
                sheet.Cells["C1"].PutValue("Sales");

                string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Office Supplies", "Office Supplies" };
                string[] regions = { "North", "South", "North", "South", "North", "South" };
                double[] sales = { 1200, 1500, 800, 950, 400, 600 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (0‑based index)
                    sheet.Cells[row, 0].PutValue(categories[i]);
                    sheet.Cells[row, 1].PutValue(regions[i]);
                    sheet.Cells[row, 2].PutValue(sales[i]);
                }

                // Add a pivot table based on the data range
                PivotTableCollection pivots = sheet.PivotTables;

                // Use the non‑obsolete overload that returns a PivotTable object
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the old Add method
                    IsXlsClassic = true
                };
                // Destination cell E3 -> row index 2, column index 4 (0‑based)
                PivotTable pivot = pivots.Add("=Sheet1!A1:C7", 2, 4, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Show values as percent of column total for each data field
                foreach (PivotField dataField in pivot.DataFields)
                {
                    dataField.ShowValuesAs(
                        PivotFieldDataDisplayFormat.PercentageOfColumn, // display as % of column total
                        -1,                                            // base field (not required)
                        PivotItemPositionType.Custom,                 // base item position (not required)
                        -1);                                           // base item (not required)
                }

                // Refresh the cache and calculate the pivot table
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotShowValuesAsPercent.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
