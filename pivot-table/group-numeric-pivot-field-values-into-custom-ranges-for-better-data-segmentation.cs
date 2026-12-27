using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotNumericGroupingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Sample data rows
                string[,] data = new string[,]
                {
                    { "Electronics", "North", "1200" },
                    { "Electronics", "South", "3400" },
                    { "Electronics", "East",  "7200" },
                    { "Clothing",    "North", "800"  },
                    { "Clothing",    "South", "1500" },
                    { "Clothing",    "East",  "2600" },
                    { "Food",        "North", "400"  },
                    { "Food",        "South", "950"  },
                    { "Food",        "East",  "1800" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(double.Parse(data[i, 2]));
                }

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // -----------------------------------------------------------------
                // Define the source data range (A1:C10)
                string sourceRange = "=Sheet1!A1:C10";

                // Destination top‑left cell for the PivotTable (E3)
                // Row and column indexes are zero‑based, so E3 => row 2, column 4
                PivotTableCreateOptions createOptions = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the obsolete overload
                    IsXlsClassic = true
                };

                // Add the pivot table and obtain the instance directly
                PivotTable pivotTable = sheet.PivotTables.Add(sourceRange, 2, 4, createOptions);

                // Add fields to the PivotTable
                // Row fields: Category and Region
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");

                // Data field: Sales (numeric)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // 3. Create numeric groups for the Sales field
                // -----------------------------------------------------------------
                // The Sales field is the first (and only) data field
                PivotField salesField = pivotTable.DataFields[0];

                // Group the Sales field into ranges: 0‑1000, 1000‑2000, …, 4000‑5000, >5000
                // Using the overload: GroupBy(double start, double end, double interval, bool newField)
                bool grouped = salesField.GroupBy(0, 5000, 1000, true);
                if (!grouped)
                {
                    Console.WriteLine("The Sales field could not be grouped with the specified numeric ranges.");
                }
                else
                {
                    Console.WriteLine("Numeric grouping applied successfully.");
                }

                // -----------------------------------------------------------------
                // 4. Refresh the PivotTable to reflect the new grouping
                // -----------------------------------------------------------------
                // Refresh the underlying cache and recalculate the pivot data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "PivotNumericCustomGrouping.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected exception will be printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}