// Title: Show pivot table values as % of column total with Aspose.Cells for .NET (C#) using ShowValuesAs
// Common Searches: Aspose.Cells C# set pivot data field to show percentage of column total | Using ShowValuesAs method to display column percentages in an Aspose.Cells pivot table | Create a pivot table with column total percentages in a .NET workbook using Aspose.Cells | Configure PivotTable data field to PercentageOfColumn in C# Aspose.Cells example | Aspose.Cells non‑obsolete PivotTableCreateOptions usage for percentage display
// Tags: Aspose.Cells pivot ShowValuesAs PercentageOfColumn | C# Aspose.Cells pivot table column percentage | Aspose.Cells non‑obsolete PivotTableCreateOptions | Aspose.Cells calculate pivot data | Aspose.Cells save workbook as xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableShowValuesAsPercent
{
    // The sample creates a workbook, adds sample sales data, builds a pivot table with Category rows, Quarter columns, and Sales values, then uses the ShowValuesAs method with PivotShowValuesAsType.PercentageOfColumn to display sales as a percentage of each column total, refreshes the cache, calculates the results, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data that will be used as the pivot source.
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Quarter");
                sheet.Cells["C1"].PutValue("Sales");

                string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Electronics", "Furniture" };
                string[] quarters   = { "Q1", "Q2", "Q1", "Q2", "Q3", "Q3" };
                double[] sales      = { 1200, 1500, 800, 1100, 1300, 900 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (A2)
                    sheet.Cells[row, 0].PutValue(categories[i]); // Column A
                    sheet.Cells[row, 1].PutValue(quarters[i]);   // Column B
                    sheet.Cells[row, 2].PutValue(sales[i]);     // Column C
                }

                // 3. Add a PivotTable to the worksheet using the non‑obsolete overload.
                string sourceRange = "=Sheet1!A1:C7";
                int destRow = 2; // zero‑based row index for cell E3
                int destCol = 4; // zero‑based column index for cell E3
                PivotTableCreateOptions options = new PivotTableCreateOptions(); // default options

                PivotTableCollection pivotTables = sheet.PivotTables;
                PivotTable pivot = pivotTables.Add(sourceRange, destRow, destCol, options);

                // 4. Add fields to the PivotTable areas.
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Quarter");
                int dataFieldPos = pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                PivotField dataField = pivot.DataFields[dataFieldPos];

                // 5. Configure the data field to show values as % of column total.
                // Use the newer ShowValuesAs method.
                dataField.ShowValuesAs(PivotShowValuesAsType.PercentageOfColumn, -1, -1);
                dataField.DisplayName = "Sales (% of Column)";

                // 6. Refresh the pivot cache and calculate the results.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 7. Save the workbook to a file.
                string outputPath = "PivotTable_PercentOfColumn.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created successfully. File saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
