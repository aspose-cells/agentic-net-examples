// Title: Set PivotTable MissingItemsLimit to Max in Aspose.Cells for .NET to include all items
// Common Searches: Aspose.Cells C# how to set PivotTable MissingItemsLimit to Max | include every distinct row item in an Aspose.Cells pivot table | refresh pivot cache after changing MissingItemsLimit with Aspose.Cells | C# example of configuring MissingItemsLimit for large pivot tables | why are some categories omitted in Aspose.Cells pivot tables and how to fix
// Tags: Aspose.Cells PivotTable MissingItemsLimit Max | C# set pivot missing items limit | Aspose.Cells refresh pivot data cache | include all unique items in pivot table | Aspose.Cells pivot table configuration .xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotMissingItemsLimitDemo
{
    // The sample creates a workbook, fills it with category, subcategory, year, and amount data, adds a PivotTable, sets its MissingItemsLimit to Max to retain every distinct item, refreshes and calculates the pivot, and saves the result as an XLSX file using Aspose.Cells for .NET.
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

                // ------------------------------------------------------------
                // 1. Populate sample data that will be used for the pivot table
                // ------------------------------------------------------------
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "SubCategory";
                cells["C1"].Value = "Year";
                cells["D1"].Value = "Amount";

                // Data rows (intentionally include more distinct items than the default limit)
                string[] categories = { "Fruit", "Vegetable", "Grain", "Protein", "Dairy" };
                string[] subCategories = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z" };
                int startRow = 1;
                Random rnd = new Random();

                foreach (string cat in categories)
                {
                    foreach (string sub in subCategories)
                    {
                        // Create a few rows for each combination with random years and amounts
                        for (int i = 0; i < 3; i++)
                        {
                            int row = startRow++;
                            cells[row, 0].Value = cat;
                            cells[row, 1].Value = sub;
                            cells[row, 2].Value = 2018 + rnd.Next(0, 5); // Year between 2018-2022
                            cells[row, 3].Value = rnd.Next(10, 1000);   // Random amount
                        }
                    }
                }

                // ------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // ------------------------------------------------------------
                // Define the data range string (e.g., A1:D<lastRow>)
                string dataRange = $"=Sheet1!A1:D{startRow}";
                // Destination cell for the pivot table
                string pivotDestination = "F3";

                // Add the pivot table to the worksheet
                int pivotIndex = sheet.PivotTables.Add(dataRange, pivotDestination, "DemoPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row fields: Category and SubCategory
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                // Column field: Year
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                // Data field: Amount (sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // ------------------------------------------------------------
                // 3. Set MissingItemsLimit to Max to retain all unique items
                // ------------------------------------------------------------
                pivot.MissingItemsLimit = PivotMissingItemLimitType.Max;

                // ------------------------------------------------------------
                // 4. Refresh and calculate the pivot table data
                // ------------------------------------------------------------
                // RefreshData pulls the latest source data into the pivot cache.
                // CalculateData computes the results and writes them to the worksheet.
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 5. Save the workbook to a file
                // ------------------------------------------------------------
                string outputPath = "PivotMissingItemsLimitDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors to the console
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
