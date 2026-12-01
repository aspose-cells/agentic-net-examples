// Title: Save an Aspose.Cells workbook with a configured PivotTable to XLSX using default save options (C#)
// Common Searches: Aspose.Cells C# create pivot table and export workbook as .xlsx | how to refresh and calculate a PivotTable before saving with Aspose.Cells | default save options for workbook containing a PivotTable in Aspose.Cells .NET | C# code to add a styled PivotTable and save to Excel using Aspose.Cells | save workbook with PivotTable to Excel file without specifying SaveOptions in Aspose.Cells
// Tags: pivot table creation with Aspose.Cells .NET | saving workbook to XLSX using Aspose.Cells default settings | refreshing and calculating pivot data in Aspose.Cells | applying built‑in pivot table style in Aspose.Cells | configuring row column data fields for Aspose.Cells pivot

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableSaveDemo
{
    // The example creates a new workbook, populates it with sample fruit sales data, adds a PivotTable, configures row, column, and data fields, applies a built‑in style, refreshes and calculates the pivot data, and finally saves the workbook as an XLSX file using Aspose.Cells' default save options.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "PivotTableDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                Cells cells = sheet.Cells;
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Sample rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2021 };
                int[,] amounts = {
                    { 50, 90 },   // Grape
                    { 60, 100 },  // Blueberry
                    { 70, 110 },  // Kiwi
                    { 80, 120 }   // Cherry
                };

                int row = 2; // Excel rows are 1‑based; start at row 2 for data
                for (int i = 0; i < fruits.Length; i++)
                {
                    for (int j = 0; j < years.Length; j++)
                    {
                        cells[$"A{row}"].PutValue(fruits[i]);
                        cells[$"B{row}"].PutValue(years[j]);
                        cells[$"C{row}"].PutValue(amounts[i, j]);
                        row++;
                    }
                }

                // 3. Create a PivotTable
                PivotTableCollection pivots = sheet.PivotTables;
                // Define the source data range (A1:C9 in this example)
                string sourceData = $"=Sheet1!A1:C{row - 1}";
                // Destination top‑left cell for the pivot table
                string destinationCell = "E3";
                // Add the pivot table and retrieve the instance
                int pivotIndex = pivots.Add(sourceData, destinationCell, "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Configure the pivot table fields
                // Row field: Fruit
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                // Column field: Year
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                // Data field: Amount (sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Optional: Apply a built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Optional: Rename the data field header
                pivot.DataFieldHeaderName = "Total Amount";

                // 5. Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // 6. Save the workbook using default save options (extension determines format)
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook with PivotTable saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
