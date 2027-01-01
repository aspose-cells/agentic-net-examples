using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotMissingItemsLimitDemo
{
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
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "SubCategory";
                cells["C1"].Value = "Year";
                cells["D1"].Value = "Amount";

                // Data rows (more rows than typical default limit to demonstrate the effect)
                string[] categories = { "Fruit", "Vegetable", "Grain", "Dairy", "Meat" };
                string[] subCategories = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z" };
                Random rnd = new Random();

                int row = 1;
                for (int year = 2015; year <= 2025; year++)
                {
                    foreach (var cat in categories)
                    {
                        foreach (var sub in subCategories)
                        {
                            cells[row, 0].Value = cat;
                            cells[row, 1].Value = sub;
                            cells[row, 2].Value = year;
                            cells[row, 3].Value = rnd.Next(10, 1000);
                            row++;
                        }
                    }
                }

                // Define the source range for the pivot table
                string sourceRange = $"=Sheet1!A1:D{row}";
                // Destination top-left cell for the pivot table
                string destination = "F3";

                // Add the pivot table
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "AllDataPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Set MissingItemsLimit to Max to retain all unique items (>32,500)
                pivot.MissingItemsLimit = PivotMissingItemLimitType.Max;

                // Refresh data and calculate the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotMissingItemsLimitDemo.xlsx";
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