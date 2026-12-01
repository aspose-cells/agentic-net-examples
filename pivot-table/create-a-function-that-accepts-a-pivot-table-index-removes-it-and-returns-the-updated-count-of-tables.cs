// Title: C# method to remove a pivot table by its zero‑based index and return the remaining pivot table count using Aspose.Cells
// Common Searches: Aspose.Cells C# remove pivot table at specific index and get remaining count | how to delete a pivot table from a worksheet by zero based index in .NET | C# example for removing a pivot table and checking remaining tables with Aspose.Cells | remove pivot table from Excel workbook using Aspose.Cells API and retrieve updated table count | function to validate worksheet and remove pivot table by index in Aspose.Cells for .NET
// Tags: Aspose.Cells remove pivot table by index | PivotTableCollection RemoveAt method C# | update pivot table count after deletion Aspose.Cells | Excel workbook pivot table management Aspose.Cells | C# validate worksheet before pivot table removal

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotTableRemoval
{
    // Provides a static C# method that validates the worksheet, checks the zero‑based pivot table index, removes the specified pivot table from the worksheet's PivotTables collection using the RemoveAt API, and returns the new count of remaining pivot tables.
    class Program
    {
        /// <param name="worksheet">The worksheet that contains the pivot tables.</param>
        /// <param name="pivotIndex">Zero‑based index of the pivot table to remove.</param>
        /// <returns>The number of pivot tables remaining on the worksheet after removal.</returns>
        public static int RemovePivotTableByIndex(Worksheet worksheet, int pivotIndex)
        {
            if (worksheet == null)
                throw new ArgumentNullException(nameof(worksheet));

            PivotTableCollection pivots = worksheet.PivotTables;

            if (pivotIndex < 0 || pivotIndex >= pivots.Count)
                throw new ArgumentOutOfRangeException(nameof(pivotIndex), $"Pivot table index must be between 0 and {pivots.Count - 1}.");

            // Aspose.Cells provides RemoveAt on the collection.
            pivots.RemoveAt(pivotIndex);

            // Return the new count.
            return pivots.Count;
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data for the pivot table.
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue(2020);
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue(2021);
                cells["C3"].PutValue(150);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue(2020);
                cells["C4"].PutValue(80);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue(2021);
                cells["C5"].PutValue(95);

                // -----------------------------------------------------------------
                // 2. Add a pivot table to the worksheet.
                // -----------------------------------------------------------------
                // Define the source data range.
                string sourceData = "A1:C5";

                // Destination cell for the pivot table.
                string destCell = "E3";

                // Add the pivot table; the method returns the index of the new pivot table.
                int pivotIndex = sheet.PivotTables.Add(sourceData, destCell, "PivotTable1");

                // Configure the pivot table (simple layout).
                PivotTable pivot = sheet.PivotTables[pivotIndex];
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Category
                pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Year
                pivot.AddFieldToArea(PivotFieldType.Data, 2);    // Amount

                Console.WriteLine($"Pivot tables before removal: {sheet.PivotTables.Count}");

                // -----------------------------------------------------------------
                // 3. Remove the pivot table using the helper function.
                // -----------------------------------------------------------------
                int remainingCount = RemovePivotTableByIndex(sheet, pivotIndex);
                Console.WriteLine($"Pivot tables after removal: {remainingCount}");

                // -----------------------------------------------------------------
                // 4. Save the workbook to verify the result (optional).
                // -----------------------------------------------------------------
                string outputPath = "PivotTableRemovalResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
