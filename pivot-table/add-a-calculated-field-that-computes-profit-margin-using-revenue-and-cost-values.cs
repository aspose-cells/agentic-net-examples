// Title: Create a profit‑margin calculated field in an Aspose.Cells pivot table using C#
// Common Searches: Aspose.Cells C# add calculated field profit margin to pivot table | how to define (Revenue - Cost) / Revenue as calculated field in Aspose.Cells pivot | C# example of profit margin calculated field in Excel pivot using Aspose.Cells | Aspose.Cells pivot table calculated field formula syntax for profit margin | refresh pivot cache after adding calculated field with Aspose.Cells .NET
// Tags: profit margin formula calculated field Aspose.Cells | pivot table calculated field implementation C# | Aspose.Cells pivot cache refresh method | Excel profit margin calculation Aspose.Cells .NET | C# Aspose.Cells pivot table example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsCalculatedFieldDemo
{
    // The sample creates a workbook, populates it with Region, Product, Revenue, and Cost data, builds a pivot table on that range, adds a calculated field named ProfitMargin defined as (Revenue - Cost) / Revenue, places the field in the data area, refreshes the pivot cache, calculates the results, and saves the file as CalculatedFieldProfitMargin.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SourceData";

                // 2. Populate sample data: Region, Product, Revenue, Cost
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Revenue");
                cells["D1"].PutValue("Cost");

                // Sample rows (mixed types, so use object[,])
                object[,] data = new object[,]
                {
                    { "North", "Apple",  1200,  800 },
                    { "North", "Banana", 1500,  900 },
                    { "South", "Apple",  1100,  700 },
                    { "South", "Banana", 1300,  850 },
                    { "East",  "Apple",  1000,  600 },
                    { "East",  "Banana", 1400,  950 },
                    { "West",  "Apple",  1150,  750 },
                    { "West",  "Banana", 1600, 1000 }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // data starts at row 2 (index 1)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(Convert.ToDouble(data[i, 2]));
                    cells[$"D{row}"].PutValue(Convert.ToDouble(data[i, 3]));
                }

                // 3. Create a pivot table based on the data range
                PivotTableCollection pivots = sheet.PivotTables;
                // Data range A1:D9 (including header row)
                int pivotIndex = pivots.Add("=Sheet1!A1:D9", "F2", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Revenue");
                pivot.AddFieldToArea(PivotFieldType.Data, "Cost");

                // 5. Add a calculated field "ProfitMargin" = (Revenue - Cost) / Revenue
                string calcFieldFormula = "=('Revenue' - 'Cost') / 'Revenue'";
                pivot.AddCalculatedField("ProfitMargin", calcFieldFormula);

                // 6. Add the calculated field to the Data area so it appears in the pivot report
                pivot.AddFieldToArea(PivotFieldType.Data, "ProfitMargin");

                // 7. Refresh and calculate the pivot table
                // RefreshData() is obsolete; using PivotCache.Refresh() instead
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 8. Save the workbook
                string outputPath = "CalculatedFieldProfitMargin.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
