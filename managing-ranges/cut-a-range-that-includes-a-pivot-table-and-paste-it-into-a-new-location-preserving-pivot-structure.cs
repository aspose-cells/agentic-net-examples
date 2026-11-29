// Title: How to cut a data range that contains a pivot table and paste it to a new location while preserving the pivot using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move pivot table with its source data to another range | cut and paste range with pivot table preserving structure Aspose.Cells .NET | recreate pivot table after relocating source data using Aspose.Cells C# | programmatically copy data range and pivot table to a new location with Aspose.Cells | remove old pivot and add new one after moving data range in C# Aspose.Cells
// Tags: cut range including pivot Aspose.Cells | relocate pivot source data C# | preserve pivot layout after move .NET | programmatic pivot recreation Aspose.Cells | copy range and pivot table Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace CutPastePivotDemo
{
    // The example creates a workbook, adds sample data and a pivot table, copies the data range to a new location, clears the original range, removes the original pivot, creates a new pivot referencing the moved data, and saves the file, demonstrating how to cut and paste a range that includes a pivot table while keeping the pivot structure intact.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate sample data (A1:C5)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("SubCategory");
                sheet.Cells["C1"].PutValue("Amount");

                sheet.Cells["A2"].PutValue("Fruit");
                sheet.Cells["B2"].PutValue("Apple");
                sheet.Cells["C2"].PutValue(120);

                sheet.Cells["A3"].PutValue("Fruit");
                sheet.Cells["B3"].PutValue("Banana");
                sheet.Cells["C3"].PutValue(80);

                sheet.Cells["A4"].PutValue("Vegetable");
                sheet.Cells["B4"].PutValue("Carrot");
                sheet.Cells["C4"].PutValue(150);

                sheet.Cells["A5"].PutValue("Vegetable");
                sheet.Cells["B5"].PutValue("Broccoli");
                sheet.Cells["C5"].PutValue(90);

                // Add a pivot table using the data range A1:C5 and place it at E1
                int pivotIndex = sheet.PivotTables.Add("=DataSheet!A1:C5", "E1", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure the pivot table: Category as row field, Amount as data field
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);   // Category column
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);  // Amount column

                // Calculate the pivot table data
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // Cut operation: move the data range and the pivot table together
                // ------------------------------------------------------------

                // Define source data range (including the original data)
                Aspose.Cells.Range srcDataRange = sheet.Cells.CreateRange("A1:C5");

                // Define destination data range (where we want to paste the data)
                Aspose.Cells.Range destDataRange = sheet.Cells.CreateRange("J1:L5");

                // Copy data (including formulas, if any) from source to destination
                destDataRange.CopyData(srcDataRange);
                Console.WriteLine("Data range copied from A1:C5 to J1:L5.");

                // Clear the original data range to complete the "cut"
                srcDataRange.ClearContents();
                Console.WriteLine("Original data range A1:C5 cleared.");

                // Remove the old pivot table
                sheet.PivotTables.RemoveAt(pivotIndex);

                // Add a new pivot table at the new location referencing the moved data (J7)
                int newPivotIndex = sheet.PivotTables.Add("=DataSheet!J1:L5", "J7", "PivotTable2");
                PivotTable newPivot = sheet.PivotTables[newPivotIndex];

                // Re‑configure the new pivot table
                newPivot.AddFieldToArea(PivotFieldType.Row, 0);   // Category column
                newPivot.AddFieldToArea(PivotFieldType.Data, 2);  // Amount column

                // Calculate the new pivot table data
                newPivot.CalculateData();

                // Save the workbook
                string outputPath = "CutPastePivotDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper method to convert zero‑based row/column indexes to Excel cell name (e.g., 0,0 => A1)
        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            // Convert column index to letters
            string columnName = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar(65 + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }
            // Row index is zero‑based, so add 1
            return $"{columnName}{rowIndex + 1}";
        }
    }
}
