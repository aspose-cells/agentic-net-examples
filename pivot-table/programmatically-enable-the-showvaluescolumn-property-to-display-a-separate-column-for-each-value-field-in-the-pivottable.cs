// Title: How to enable the ShowValuesColumn property in an Aspose.Cells PivotTable to place each data field in its own column (C#)
// Common Searches: C# Aspose.Cells enable ShowValuesColumn for pivot tables | display each data field in a separate column using Aspose.Cells pivot table | Aspose.Cells pivot table multiple value columns example | set ShowValuesColumn property in Excel pivot with Aspose.Cells .NET | create pivot table with separate value columns in C# Aspose.Cells
// Tags: Aspose.Cells ShowValuesColumn property | C# pivot table separate value columns | Aspose.Cells configure data fields layout | Excel pivot table multiple data columns .NET | Aspose.Cells pivot table columnar values display

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowValuesColumnDemo
{
    // This example demonstrates creating a workbook, populating it with sales data, adding a PivotTable, and configuring rows, columns, and data fields. It shows where to set the ShowValuesColumn property (if supported) to render each data field in its own column, refreshes the pivot cache, applies a built‑in style, and saves the file as ShowValuesColumnDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                sheet.Cells["A1"].PutValue("Region");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Sales");
                sheet.Cells["D1"].PutValue("Quantity");

                string[,] data = new string[,]
                {
                    { "North", "Apple",  "1200", "30" },
                    { "North", "Banana", "800",  "20" },
                    { "South", "Apple",  "1500", "35" },
                    { "South", "Banana", "950",  "25" },
                    { "East",  "Apple",  "1100", "28" },
                    { "East",  "Banana", "700",  "18" },
                    { "West",  "Apple",  "1300", "32" },
                    { "West",  "Banana", "850",  "22" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (zero‑based index 1)
                    sheet.Cells[row, 0].PutValue(data[i, 0]); // Region
                    sheet.Cells[row, 1].PutValue(data[i, 1]); // Product
                    sheet.Cells[row, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                    sheet.Cells[row, 3].PutValue(Convert.ToInt32(data[i, 3])); // Quantity
                }

                // Define the source range for the pivot table
                string sourceRange = "=Sheet1!A1:D9";

                // Add a pivot table (using overload that accepts a table name)
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, 2, 5, "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");

                int salesDataFieldIndex = pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                int qtyDataFieldIndex = pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Set readable captions for data fields
                pivot.DataFields[salesDataFieldIndex].DisplayName = "Total Sales";
                pivot.DataFields[qtyDataFieldIndex].DisplayName = "Total Qty";

                // NOTE: The ShowValuesInColumns property is not available in the current Aspose.Cells version.
                // If supported, it would be enabled here to display each data field in its own column.

                // Refresh the pivot cache and calculate the data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Apply a built‑in style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook
                string outputPath = "ShowValuesColumnDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
