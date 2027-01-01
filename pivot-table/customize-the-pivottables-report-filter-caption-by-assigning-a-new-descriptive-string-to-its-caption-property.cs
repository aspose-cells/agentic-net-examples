// Title: Set a custom report filter caption for a PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change pivot table report filter label | how to rename page field caption in Aspose.Cells pivot table | custom display name for pivot table filter using Aspose.Cells .NET | set pivot table page field DisplayName in C# Aspose.Cells | modify pivot table report filter caption programmatically with Aspose.Cells | Aspose.Cells example for changing pivot filter caption
// Tags: Aspose.Cells pivot table report filter caption | C# set pivot page field display name | Aspose.Cells modify pivot filter label | pivot table custom filter caption .NET | PivotTableCreateOptions non‑obsolete overload | save workbook as xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableReportFilterCaptionDemo
{
    // The example creates a workbook, fills it with sample data, adds a PivotTable using the non‑obsolete Add method, assigns the "Region" field as a page (report filter) field, changes its DisplayName to a custom caption, refreshes the cache, applies a style, and saves the result as an XLSX file.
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

                // Populate sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                string[] regions = { "North", "South", "East", "West" };
                Random rnd = new Random();

                int row = 2;
                for (int i = 0; i < 20; i++)
                {
                    cells[$"A{row}"].PutValue(products[rnd.Next(products.Length)]);
                    cells[$"B{row}"].PutValue(regions[rnd.Next(regions.Length)]);
                    cells[$"C{row}"].PutValue(rnd.Next(100, 1000));
                    row++;
                }

                // Add a pivot table using the non‑obsolete overload
                PivotTableCollection pivots = sheet.PivotTables;
                var options = new PivotTableCreateOptions(); // default options

                // Destination cell E5 -> row index 4, column index 4 (zero‑based)
                PivotTable pivot = pivots.Add($"=Sheet1!A1:C{row - 1}", 4, 4, options);

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.AddFieldToArea(PivotFieldType.Page, "Region");

                // Change the caption of the report filter (page field)
                if (pivot.PageFields.Count > 0)
                {
                    PivotField reportFilter = pivot.PageFields[0];
                    reportFilter.DisplayName = "Select Sales Region";
                }

                // Refresh cache and calculate data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Apply a style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook
                string outputPath = "PivotReportFilterCaptionDemo.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
