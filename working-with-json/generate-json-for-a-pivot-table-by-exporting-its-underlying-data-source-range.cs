using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Utility;

namespace PivotTableJsonExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");
                cells["D1"].PutValue("Price");

                // Sample data rows
                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);
                cells["D2"].PutValue(0.5);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(150);
                cells["D3"].PutValue(0.3);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(200);
                cells["D4"].PutValue(0.2);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Tomato");
                cells["C5"].PutValue(180);
                cells["D5"].PutValue(0.4);

                // -----------------------------------------------------------------
                // 2. Add a pivot table based on the data range A1:D5
                // -----------------------------------------------------------------
                string sourceRange = "A1:D5";
                string destination = "F3";

                // Add the pivot table (classic overload kept for simplicity)
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure the pivot table (Category as row, Product as column, Sum of Quantity as data)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Category
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Product
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);    // Quantity

                // Refresh the pivot cache and calculate data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 3. Export the underlying data source range of the pivot table to JSON
                // -----------------------------------------------------------------
                // The data source range is the same as the source range used to create the pivot table
                Aspose.Cells.Range dataSourceRange = sheet.Cells.CreateRange(sourceRange);

                // Set up JSON export options
                ExportRangeToJsonOptions jsonOptions = new ExportRangeToJsonOptions
                {
                    HasHeaderRow = true,    // Treat first row as header
                    ExportAsString = false // Export values with their native types
                };

                // Export the range to a JSON string
                string jsonResult = JsonUtility.ExportRangeToJson(dataSourceRange, jsonOptions);

                // Output JSON to console
                Console.WriteLine("Exported JSON:");
                Console.WriteLine(jsonResult);

                // Save JSON to a file
                string jsonFilePath = Path.Combine(Environment.CurrentDirectory, "PivotDataSource.json");
                File.WriteAllText(jsonFilePath, jsonResult);
                Console.WriteLine($"JSON saved to: {jsonFilePath}");

                // Optionally, save the workbook to verify the pivot table
                string workbookPath = Path.Combine(Environment.CurrentDirectory, "PivotDemo.xlsx");
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}