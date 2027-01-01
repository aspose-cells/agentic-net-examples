using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the PivotTable
                // -----------------------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Price");

                // Sample rows
                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "10", "1.20" },
                    { "Fruit", "Banana", "15", "0.80" },
                    { "Fruit", "Orange", "12", "1.00" },
                    { "Vegetable", "Carrot", "20", "0.50" },
                    { "Vegetable", "Tomato", "18", "0.70" },
                    { "Beverage", "Tea",    "25", "2.00" },
                    { "Beverage", "Coffee", "30", "2.50" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    sheet.Cells[row, 0].PutValue(data[i, 0]); // Category
                    sheet.Cells[row, 1].PutValue(data[i, 1]); // Product
                    sheet.Cells[row, 2].PutValue(int.Parse(data[i, 2])); // Quantity
                    sheet.Cells[row, 3].PutValue(double.Parse(data[i, 3])); // Price
                }

                // -----------------------------------------------------------------
                // 3. Create a PivotTable based on the data range
                // -----------------------------------------------------------------
                // Define the source data range (including headers)
                string sourceData = "=Data!A1:D7";

                // Destination cell for the pivot table (row 2, column 5 -> cell F3)
                int destRow = 2;
                int destColumn = 5;

                // Add the pivot table using the non‑obsolete overload (returns PivotTable)
                PivotTableCollection pivots = sheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions(); // default options
                PivotTable pivot = pivots.Add(sourceData, destRow, destColumn, options);

                // Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");
                pivot.AddFieldToArea(PivotFieldType.Data, "Price");

                // Refresh and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 4. Insert a slicer linked to the PivotTable
                // -----------------------------------------------------------------
                // Add the slicer (positioned at the top‑left of the worksheet)
                int slicerIndex = sheet.Slicers.Add(pivot, 0, 0, "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Link the slicer to the pivot table
                slicer.AddPivotConnection(pivot);

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "SlicerLinkedToPivot.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}