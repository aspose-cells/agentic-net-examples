// Title: Set a dash character for empty cells in an Aspose.Cells pivot table using C#
// Common Searches: Aspose.Cells C# pivot table show dash for blank cells | how to replace null values with '-' in Aspose.Cells pivot tables | C# code to display empty pivot table cells as a dash in Excel | Aspose.Cells DisplayNullString property example for pivot tables | set NullString for empty cells in Aspose.Cells pivot table C#
// Tags: Aspose.Cells pivot table null string setting | C# configure empty cell placeholder in Excel pivot | dash character for blank values in Aspose.Cells pivot | Aspose.Cells pivot table empty cell formatting | Excel .xlsx pivot table null handling with Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data containing nulls, builds a pivot table, and configures it to show a dash ('-') for empty cells by enabling DisplayNullString and setting NullString to '-'. The pivot is refreshed, calculated, and saved as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data with some null (empty) values
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Sample rows
            string[] products = { "Apple", "Banana", null, "Orange" };
            string[] regions  = { "North", null, "South", "East" };
            double?[] sales   = { 1200, 800, null, 1500 };

            for (int i = 0; i < products.Length; i++)
            {
                // Column A – Product
                cells[i + 2, 0].PutValue(products[i]);

                // Column B – Region
                cells[i + 2, 1].PutValue(regions[i]);

                // Column C – Sales (may be null)
                if (sales[i].HasValue)
                    cells[i + 2, 2].PutValue(sales[i].Value);
                else
                    cells[i + 2, 2].PutValue(null);
            }

            // Add a pivot table that uses the data range A1:C5 and place it at E3
            int pivotIndex = worksheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "SalesPivot");
            PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

            // Configure the pivot table fields
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Set the option to display empty cells as a dash ("-")
            pivotTable.DisplayNullString = true;
            pivotTable.NullString = "-";

            // Refresh the pivot table data and calculate the results
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Save the workbook
            string outputPath = "PivotDisplayDash.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
