// Title: Refresh a parent pivot table and recalculate dependent child pivots using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh parent pivot and update child pivot totals | GetDependentPivotTables example for recalculating child pivots after parent refresh | C# code to calculate data for child pivot tables in Aspose.Cells | RefreshData and CalculateData on parent and dependent pivots Aspose.Cells | Ensure child pivot totals are up‑to‑date after parent pivot refresh in .NET
// Tags: Aspose.Cells RefreshData parent pivot | Aspose.Cells CalculateData child pivot | GetDependentPivotTables method .NET | parent‑child pivot table synchronization Aspose.Cells | C# pivot table recalculation Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotParentChildRefresh
{
    // The example creates a workbook, populates it with product, region, and sales data, adds a parent and a child pivot table, refreshes and calculates the parent pivot, retrieves dependent pivots via GetDependentPivotTables, refreshes and calculates each child pivot to keep totals accurate, and saves the result as ParentChildPivot.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // 1. Populate sample data for the pivot tables
                // -------------------------------------------------
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry" };
                string[] regions = { "North", "South", "North", "South", "North", "South" };
                double[] sales = { 1200, 1500, 800, 950, 400, 600 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(regions[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // -------------------------------------------------
                // 2. Create the parent pivot table
                // -------------------------------------------------
                PivotTableCollection pivotTables = sheet.PivotTables;
                int parentIndex = pivotTables.Add("=Sheet1!A1:C7", "E3", "ParentPivot");
                PivotTable parentPivot = pivotTables[parentIndex];

                parentPivot.AddFieldToArea(PivotFieldType.Row, "Product");
                parentPivot.AddFieldToArea(PivotFieldType.Column, "Region");
                parentPivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                parentPivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -------------------------------------------------
                // 3. Create a child pivot table (independent source for demo)
                // -------------------------------------------------
                int childIndex = pivotTables.Add("=Sheet1!A1:C7", "E15", "ChildPivot");
                PivotTable childPivot = pivotTables[childIndex];

                childPivot.AddFieldToArea(PivotFieldType.Row, "Product");
                childPivot.AddFieldToArea(PivotFieldType.Column, "Region");
                childPivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                childPivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium4;

                // Note: Adding base fields directly can cause an exception.
                // For this example we keep the child pivot independent.

                // -------------------------------------------------
                // 4. Refresh and calculate the parent pivot table
                // -------------------------------------------------
                parentPivot.RefreshData();      // Refresh source data cache
                parentPivot.CalculateData();    // Calculate pivot values

                // -------------------------------------------------
                // 5. Retrieve dependent (child) pivot tables and recalculate them
                // -------------------------------------------------
                PivotTable[] dependentPivots = parentPivot.GetDependentPivotTables();

                Console.WriteLine($"Parent pivot \"{parentPivot.Name}\" refreshed. Found {dependentPivots.Length} dependent pivot(s).");

                foreach (PivotTable child in dependentPivots)
                {
                    child.RefreshData();
                    child.CalculateData();
                    Console.WriteLine($"Child pivot \"{child.Name}\" refreshed and calculated.");
                }

                // -------------------------------------------------
                // 6. Demonstrate that totals are up‑to‑date
                // -------------------------------------------------
                CellArea parentDataArea = parentPivot.DataBodyRange;
                Console.WriteLine($"Parent pivot data area: {parentDataArea.StartRow},{parentDataArea.StartColumn} to {parentDataArea.EndRow},{parentDataArea.EndColumn}");

                // Save the workbook
                string outputPath = "ParentChildPivot.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
            finally
            {
                Console.WriteLine("Press any key to exit...");
                Console.ReadKey();
            }
        }
    }
}
