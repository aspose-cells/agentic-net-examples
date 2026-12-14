// Title: Add a custom tooltip to an Aspose.Cells PivotTable in C# using AltTextDescription
// Common Searches: how to set AltTextDescription for a pivot table with Aspose.Cells in C# | Aspose.Cells C# example for adding hover text to an Excel pivot table | set custom tooltip for whole pivot table using Aspose.Cells API | C# code to assign AltTextTitle and AltTextDescription to a pivot table
// Tags: Aspose.Cells pivot table AltTextDescription | C# Excel pivot table custom tooltip | Aspose.Cells set AltTextTitle property | Excel pivot table hover text with Aspose.Cells | pivot table tooltip implementation .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotTooltipDemo
{
    // The sample creates a workbook, populates it with sample data, adds a pivot table, and assigns a custom title and description via the AltTextTitle and AltTextDescription properties to provide a tooltip for the entire pivot table. It then refreshes the cache, calculates the data, and saves the file as PivotTableWithTooltip.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "PivotTableWithTooltip.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Office Supplies", "Office Supplies" };
                string[] products = { "Laptop", "Smartphone", "Chair", "Desk", "Pen", "Notebook" };
                double[] sales = { 1200, 800, 150, 300, 20, 45 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(products[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // Create a pivot table
                string sourceData = "=Sheet1!A1:C7";
                int destRow = 2;    // zero‑based index (row 3)
                int destColumn = 4; // zero‑based index (column E)

                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true
                };

                // Add the pivot table and obtain the PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceData, destRow, destColumn, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Set custom tooltips for the whole pivot table (Aspose.Cells does not support per‑field tooltip via Description)
                pivot.AltTextTitle = "Pivot Table Tooltip Demo";
                pivot.AltTextDescription = "Hover over the pivot table to see this custom tooltip.";

                // Refresh the pivot cache and calculate the pivot table
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel and hover over the pivot table to see the custom tooltip.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
