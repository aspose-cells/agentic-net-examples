// Title: How to recalculate pivot table totals after swapping row items with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# recalculate pivot totals after changing row item order | Update dependent pivot tables when a pivot row field is reordered in .NET | Swap region items in a pivot table and refresh calculations using Aspose.Cells | Refresh pivot cache after repositioning row field items in C# | Recalculate dependent pivot tables after pivot item position change Aspose.Cells
// Tags: pivot item order change Aspose.Cells | recalculate pivot data C# | refresh dependent pivots .NET | pivot cache refresh after row field swap | Aspose.Cells calculatedata usage

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotFormulaRecalculation
{
    // The example creates a workbook with sample sales data, builds a pivot table summarizing sales by region and product, swaps the positions of the first two region items in the row field, and then calls CalculateData to recompute the pivot totals. It also demonstrates how to locate and refresh any dependent pivot tables before saving the updated workbook.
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
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Sample data
                string[,] data = new string[,]
                {
                    { "North", "Apple",  "1200" },
                    { "North", "Banana", "800"  },
                    { "South", "Apple",  "1500" },
                    { "South", "Banana", "700"  },
                    { "East",  "Apple",  "900"  },
                    { "East",  "Banana", "1100" },
                    { "West",  "Apple",  "1300" },
                    { "West",  "Banana", "950"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Region
                    cells[i + 2, 1].PutValue(data[i, 1]); // Product
                    cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // -----------------------------------------------------------------
                // 2. Add a pivot table based on the data range
                // -----------------------------------------------------------------
                // Define the source range (including headers)
                string sourceRange = "=Sheet1!A1:C9";

                // Destination top‑left cell for the pivot table
                string destination = "E3";

                // Add the pivot table
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Region
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                // Column field: Product
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                // Data field: Sales (Sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a simple style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data for the first time
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook after initial pivot creation (optional)
                workbook.Save("Pivot_Initial.xlsx");

                Console.WriteLine("Initial pivot table created and calculated.");

                // -----------------------------------------------------------------
                // 3. Reposition items in the Row field (Region) to test dependent totals
                // -----------------------------------------------------------------
                // Get the Row field (Region)
                PivotField rowField = pivot.RowFields[0];

                // Ensure the field has items (it should after RefreshData)
                if (rowField.PivotItems.Count < 2)
                {
                    Console.WriteLine("Not enough items to reposition. Exiting.");
                    return;
                }

                // Example: swap the positions of the first two regions
                // PivotItem.Position is zero‑based
                PivotItem firstItem = rowField.PivotItems[0];
                PivotItem secondItem = rowField.PivotItems[1];

                int originalFirstPos = firstItem.Position;
                int originalSecondPos = secondItem.Position;

                // Swap positions
                firstItem.Position = originalSecondPos;
                secondItem.Position = originalFirstPos;

                Console.WriteLine($"Swapped positions of '{firstItem.Name}' and '{secondItem.Name}'.");

                // -----------------------------------------------------------------
                // 4. Recalculate the pivot table after repositioning
                // -----------------------------------------------------------------
                // RefreshData is required only if the underlying source data changed.
                // Here we only changed the item order, so we can directly calculate.
                pivot.CalculateData();

                // If there are dependent pivot tables that use this pivot as a data source,
                // they must be refreshed in the correct order.
                PivotTable[] dependentPivots = pivot.GetDependentPivotTables();
                if (dependentPivots != null && dependentPivots.Length > 0)
                {
                    Console.WriteLine($"Found {dependentPivots.Length} dependent pivot table(s). Recalculating them...");
                    foreach (PivotTable depPivot in dependentPivots)
                    {
                        // Ensure the dependent pivot uses the latest cache
                        depPivot.RefreshData();
                        depPivot.CalculateData();
                    }
                }

                // Save the workbook after repositioning and recalculation
                workbook.Save("Pivot_Repositioned.xlsx");

                Console.WriteLine("Pivot table recalculated after item repositioning and saved as 'Pivot_Repositioned.xlsx'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
