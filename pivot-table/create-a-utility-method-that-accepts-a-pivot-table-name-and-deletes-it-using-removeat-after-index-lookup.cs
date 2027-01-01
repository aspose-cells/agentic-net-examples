// Title: How to delete a named pivot table from an Excel worksheet using Aspose.Cells RemoveAt in C#
// Common Searches: C# Aspose.Cells delete pivot table by its name | Remove a specific pivot table from a worksheet using RemoveAt method | Find pivot table index and delete it with Aspose.Cells API | Programmatically delete a pivot table in .NET Excel file | Aspose.Cells example for removing a pivot table from a workbook
// Tags: Aspose.Cells remove pivot table by index | C# delete named pivot table from worksheet | PivotTableCollection RemoveAt usage | Excel pivot table deletion with Aspose.Cells .NET | utility method for pivot table removal in C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDeletionDemo
{
    // Provides a C# utility method that validates inputs, locates a worksheet, searches its PivotTableCollection for a pivot table matching a given name (case‑insensitive), and removes it with the RemoveAt method. Includes a helper that creates a sample workbook with a pivot table for demonstration, then saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be used for the demo.
            // Adjust the path as needed for your environment.
            const string workbookPath = "PivotDemo.xlsx";

            // Ensure a sample workbook exists. If not, create one with a pivot table.
            if (!System.IO.File.Exists(workbookPath))
            {
                CreateSampleWorkbook(workbookPath);
                Console.WriteLine($"Sample workbook created at '{workbookPath}'.");
            }

            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            // Name of the worksheet that contains the pivot table.
            const string sheetName = "DataSheet";

            // Name of the pivot table we want to delete.
            const string pivotTableName = "SalesPivot";

            // Attempt to delete the pivot table.
            DeletePivotTableByName(workbook, sheetName, pivotTableName);

            // Save the modified workbook.
            const string outputPath = "PivotDemo_Modified.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Modified workbook saved as '{outputPath}'.");
        }

        /// <summary>
        /// Deletes a pivot table from a specified worksheet by its name.
        /// The method looks up the pivot table index in the collection and then
        /// removes it using the RemoveAt method.
        /// </summary>
        /// <param name="workbook">The workbook containing the worksheet.</param>
        /// <param name="worksheetName">The name of the worksheet that holds the pivot table.</param>
        /// <param name="pivotTableName">The exact name of the pivot table to delete.</param>
        private static void DeletePivotTableByName(Workbook workbook, string worksheetName, string pivotTableName)
        {
            // Validate input arguments.
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrWhiteSpace(worksheetName)) throw new ArgumentException("Worksheet name cannot be null or empty.", nameof(worksheetName));
            if (string.IsNullOrWhiteSpace(pivotTableName)) throw new ArgumentException("Pivot table name cannot be null or empty.", nameof(pivotTableName));

            // Retrieve the worksheet; this will throw if the name is invalid.
            Worksheet worksheet = workbook.Worksheets[worksheetName];
            if (worksheet == null)
            {
                Console.WriteLine($"Worksheet '{worksheetName}' not found.");
                return;
            }

            // Access the collection of pivot tables on the worksheet.
            PivotTableCollection pivotTables = worksheet.PivotTables;

            // Locate the pivot table by name.
            int indexToRemove = -1;
            for (int i = 0; i < pivotTables.Count; i++)
            {
                PivotTable pt = pivotTables[i];
                if (pt != null && string.Equals(pt.Name, pivotTableName, StringComparison.OrdinalIgnoreCase))
                {
                    indexToRemove = i;
                    break;
                }
            }

            // If found, remove it; otherwise, inform the user.
            if (indexToRemove >= 0)
            {
                // RemoveAt is the direct API for deleting an item at a specific index.
                pivotTables.RemoveAt(indexToRemove);
                Console.WriteLine($"Pivot table '{pivotTableName}' successfully removed from worksheet '{worksheetName}'.");
            }
            else
            {
                Console.WriteLine($"Pivot table '{pivotTableName}' not found in worksheet '{worksheetName}'. No action taken.");
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data and a pivot table.
        /// This helper is used only for the purpose of demonstrating the deletion utility.
        /// </summary>
        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            // Create a new workbook and get the first worksheet.
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "DataSheet";

            // Populate sample data.
            ws.Cells["A1"].PutValue("Region");
            ws.Cells["B1"].PutValue("Product");
            ws.Cells["C1"].PutValue("Sales");

            ws.Cells["A2"].PutValue("North");
            ws.Cells["B2"].PutValue("Apple");
            ws.Cells["C2"].PutValue(1200);

            ws.Cells["A3"].PutValue("North");
            ws.Cells["B3"].PutValue("Banana");
            ws.Cells["C3"].PutValue(850);

            ws.Cells["A4"].PutValue("South");
            ws.Cells["B4"].PutValue("Apple");
            ws.Cells["C4"].PutValue(950);

            ws.Cells["A5"].PutValue("South");
            ws.Cells["B5"].PutValue("Banana");
            ws.Cells["C5"].PutValue(670);

            // Define the source data range for the pivot table.
            string sourceData = $"=DataSheet!A1:C5";

            // Add a pivot table to the worksheet.
            int pivotIndex = ws.PivotTables.Add(sourceData, "E3", "SalesPivot");
            PivotTable pivot = ws.PivotTables[pivotIndex];

            // Configure the pivot fields.
            pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Region
            pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Product
            pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Sales

            // Optional: set a custom name (already set via Add method).
            pivot.Name = "SalesPivot";

            // Save the workbook.
            wb.Save(filePath);
        }
    }
}
