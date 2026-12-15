// Title: Apply a built‑in PivotTable style (e.g., PivotTableStyleMedium10) to a pivot table using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells apply built‑in PivotTable style to a pivot table | set PivotTableStyleMedium10 with Aspose.Cells .NET example | enable auto formatting for pivot tables in Aspose.Cells C# | Aspose.Cells .NET create pivot table and apply visual style | apply predefined Excel pivot table style using Aspose.Cells API
// Tags: Aspose.Cells apply pivot table style | C# set PivotTableStyleMedium10 | Aspose.Cells enable pivot autoformat | programmatic Excel pivot table formatting .NET | Aspose.Cells pivot table visual style

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ApplyPivotTableStyleDemo
{
    // The sample creates a workbook, populates it with sample sales data, adds a pivot table, assigns Region, Product, and Sales fields, refreshes and calculates the data, enables automatic formatting, applies the built‑in PivotTableStyleMedium10 style, and saves the file as PivotTableWithStyle.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook (or load an existing one if you have a file)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates an empty workbook
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used as the pivot table source
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[] regions = { "North", "South", "East", "West" };
                string[] products = { "Laptop", "Phone", "Tablet" };
                Random rnd = new Random();

                int row = 1;
                for (int i = 0; i < 20; i++)
                {
                    cells[row, 0].PutValue(regions[rnd.Next(regions.Length)]);
                    cells[row, 1].PutValue(products[rnd.Next(products.Length)]);
                    cells[row, 2].PutValue(rnd.Next(500, 5000)); // random sales amount
                    row++;
                }

                // -----------------------------------------------------------------
                // 3. Add a pivot table based on the data range
                // -----------------------------------------------------------------
                // Define the source range (A1:C21) – adjust if you change the data size
                string sourceRange = $"=Sheet1!A1:C{row}";
                // Destination cell for the pivot table
                string destinationCell = "E3";

                // Add the pivot table to the worksheet
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // -----------------------------------------------------------------
                // 4. Configure the pivot table fields
                // -----------------------------------------------------------------
                // Row field: Region
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
                // Column field: Product
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");
                // Data field: Sales (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh and calculate the pivot data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 5. Apply a predefined pivot table style for consistent visual formatting
                // -----------------------------------------------------------------
                // Enable automatic formatting (optional but often required for style to take effect)
                pivotTable.IsAutoFormat = true;
                // Choose one of the built‑in styles, e.g., PivotTableStyleMedium10
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "PivotTableWithStyle.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors – do not hide failures
                Console.WriteLine("An error occurred while creating the pivot table with style:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
