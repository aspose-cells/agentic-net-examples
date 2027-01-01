// Title: Workaround for setting a custom data field separator in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# pivot table custom data field separator workaround | how to set a custom separator for multi‑field values in Aspose.Cells pivot tables | replace removed DataFieldSeparator property in Aspose.Cells .NET example | manual handling of data field separator after creating a pivot table with Aspose.Cells | Aspose.Cells pivot table delimiter for combined field values in C#
// Tags: Aspose.Cells pivot table custom delimiter | C# manual handling of pivot data field separator | Aspose.Cells Xlsx pivot table multi‑field values | Aspose.Cells data field formatting workaround | Aspose.Cells pivot table separator removal solution

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataFieldSeparatorDemo
{
    // The example creates a workbook, populates it with Category, Region, and Sales data, adds a PivotTable covering A1:C7, assigns row, column, and data fields, notes that the DataFieldSeparator property is no longer available, and demonstrates that a custom separator must be applied manually after the pivot is generated. It also sets a custom data field header name, refreshes and calculates the pivot data, and saves the file as PivotTable_With_CustomSeparator.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the pivot table
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Region";
                cells["C1"].Value = "Sales";

                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Beverage", "Beverage" };
                string[] regions = { "North", "South", "North", "South", "North", "South" };
                double[] sales = { 1200, 1500, 800, 950, 2000, 2300 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // start from row 2 (1‑based)
                    cells[$"A{row}"].Value = categories[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // Add a pivot table using the overload that returns the PivotTable object directly
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior if needed
                    IsXlsClassic = true
                };
                PivotTableCollection pivots = sheet.PivotTables;
                PivotTable pivot = pivots.Add("=Sheet1!A1:C7", 2, 4, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // The DataFieldSeparator property is no longer available.
                // If a custom separator is required for multi‑field values,
                // it must be handled manually after the pivot table is generated.

                // Optional: set a custom caption for the data field header
                pivot.DataFieldHeaderName = "Total Sales";

                // Refresh the pivot cache and calculate data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotTable_With_CustomSeparator.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
