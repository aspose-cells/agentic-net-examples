// Title: Recursively refresh all nested child pivot tables of a parent pivot table with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells refresh dependent pivot tables recursively | How to update child pivot tables after parent refresh using Aspose.Cells | GetDependentPivotTables method example in Aspose.Cells for .NET | Refresh and calculate data for nested pivot tables in Excel using C# | Programmatically synchronize hierarchy of pivot tables with Aspose.Cells
// Tags: Aspose.Cells RefreshData for pivot tables | GetDependentPivotTables API usage | recursive pivot table refresh C# | nested pivot tables synchronization Aspose.Cells | Excel workbook save after pivot update .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshNestedPivotTables
{
    // Loads an Excel workbook, locates a parent pivot table, refreshes and recalculates it, then recursively refreshes and recalculates all dependent child pivot tables using the GetDependentPivotTables method, and finally saves the updated workbook.
    class Program
    {
        /// <param name="parentPivot">The parent pivot table whose dependent pivot tables will be refreshed.</param>
        private static void RefreshDependentPivotTables(PivotTable parentPivot)
        {
            // Get all direct dependent pivot tables (children) of the current pivot table.
            // The method GetDependentPivotTables() replaces the obsolete GetChildren().
            PivotTable[] childPivots = parentPivot.GetDependentPivotTables();

            if (childPivots == null || childPivots.Length == 0)
                return;

            foreach (PivotTable child in childPivots)
            {
                // Refresh the data source of the child pivot table.
                child.RefreshData();

                // Recalculate the pivot table after refreshing.
                child.CalculateData();

                // Recursively process any nested children of this child pivot table.
                RefreshDependentPivotTables(child);
            }
        }

        static void Main(string[] args)
        {
            // Path to the source workbook. Adjust as needed.
            string inputPath = "input.xlsx";
            // Path where the updated workbook will be saved.
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // Assuming the pivot tables are on the first sheet.

                // Identify the parent pivot table by name.
                // Replace "ParentPivotTable" with the actual name of your parent pivot table.
                string parentPivotName = "ParentPivotTable";

                PivotTable parentPivot = null;
                foreach (PivotTable pt in sheet.PivotTables)
                {
                    if (pt.Name.Equals(parentPivotName, StringComparison.OrdinalIgnoreCase))
                    {
                        parentPivot = pt;
                        break;
                    }
                }

                if (parentPivot == null)
                {
                    Console.WriteLine($"Parent pivot table \"{parentPivotName}\" not found on sheet \"{sheet.Name}\".");
                    return;
                }

                // Refresh and recalculate the parent pivot table first.
                parentPivot.RefreshData();
                parentPivot.CalculateData();

                // Refresh all nested child pivot tables recursively.
                RefreshDependentPivotTables(parentPivot);

                // Save the updated workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
