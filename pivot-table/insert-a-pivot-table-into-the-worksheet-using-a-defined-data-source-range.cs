// Title: Create and insert a pivot table from a defined A1‑style range into an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to add a pivot table from a specific A1 range using Aspose.Cells C# | Aspose.Cells .NET create pivot table at cell E5 with sample data | C# define data source range for PivotTableCollection.Add in Aspose.Cells | apply style to an Aspose.Cells pivot table and refresh data programmatically | populate worksheet and generate a pivot table using Aspose.Cells for .NET
// Tags: Aspose.Cells add pivot table from range | PivotTableCollection.Add A1 style source | C# set pivot row column data fields Aspose.Cells | apply pivot table style Aspose.Cells | refresh calculate pivot data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableInsertDemo
{
    // Demonstrates creating a workbook, filling it with sample product, region, and sales data, defining an A1‑style source range, adding a pivot table at cell E5 via PivotTableCollection.Add, configuring row, column, and data fields, applying a medium style, refreshing and calculating the pivot, and saving the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "PivotTableDemo.xlsx";

            // Create a new workbook
            Workbook workbook = null;
            try
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // Populate sample data that will be used as the pivot source
                // ------------------------------------------------------------
                // Header row
                cells["A1"].Value = "Product";
                cells["B1"].Value = "Region";
                cells["C1"].Value = "Sales";

                // Sample rows
                string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry", "Apple", "Banana", "Cherry" };
                string[] regions  = { "North", "South", "North", "South", "North", "South", "East", "East", "West" };
                int[] sales      = { 1200, 1500, 800, 950, 400, 600, 700, 850, 300 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                    cells[$"A{row}"].Value = products[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // ------------------------------------------------------------
                // Define the data source range for the pivot table
                // ------------------------------------------------------------
                // The range string must be in A1 style and include the sheet name.
                // Example: "=Sheet1!A1:C10"
                string dataRange = $"=Sheet1!A1:C{products.Length + 1}";

                // ------------------------------------------------------------
                // Add a pivot table to the worksheet
                // ------------------------------------------------------------
                // Destination cell where the top‑left corner of the pivot table will appear
                string destinationCell = "E5";

                // Add the pivot table to the worksheet's PivotTables collection
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(dataRange, destinationCell, "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // ------------------------------------------------------------
                // Configure the pivot fields (rows, columns, data)
                // ------------------------------------------------------------
                // Add "Product" as a row field
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");

                // Add "Region" as a column field
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");

                // Add "Sales" as a data field (aggregated by Sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: set a style for the pivot table
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table successfully created and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released
                workbook?.Dispose();
            }
        }
    }
}
