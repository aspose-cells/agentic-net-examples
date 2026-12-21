// Title: How to set an Aspose.Cells PivotTable to Outline form in C# (.NET)
// Common Searches: Aspose.Cells C# switch pivot table to outline view programmatically | ShowInOutlineForm method usage example in Aspose.Cells for .NET | Create Excel pivot table with outline layout using Aspose.Cells API | Set pivot table layout to outline form in a C# workbook | Aspose.Cells pivot table outline form sample code
// Tags: Aspose.Cells ShowInOutlineForm method | C# pivot table outline layout | Aspose.Cells create pivot table from range | refresh and calculate pivot data Aspose.Cells | Excel pivot table outline view C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// Demonstrates creating a workbook, adding sample data, building a pivot table, assigning row/column/data fields, switching the pivot layout to Outline form with ShowInOutlineForm(), refreshing and calculating the pivot, and saving the file as an .xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet for source data
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate sample data
            dataSheet.Cells["A1"].PutValue("Date");
            dataSheet.Cells["B1"].PutValue("Product");
            dataSheet.Cells["C1"].PutValue("Sales");

            DateTime[] dates = {
                new DateTime(2023, 1, 1),
                new DateTime(2023, 1, 2),
                new DateTime(2023, 1, 3),
                new DateTime(2023, 1, 4)
            };
            string[] products = { "Apple", "Banana", "Apple", "Banana" };
            int[] sales = { 1000, 1500, 1100, 1600 };

            for (int i = 0; i < dates.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                dataSheet.Cells[row, 0].PutValue(dates[i]);
                dataSheet.Cells[row, 1].PutValue(products[i]);
                dataSheet.Cells[row, 2].PutValue(sales[i]);
            }

            // Add a new worksheet that will host the pivot table
            Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

            // Define the source range for the pivot table (including headers)
            string sourceRange = "=Data!A1:C5";

            // Add the pivot table to the pivot sheet
            int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "A3", "SalesPivot");
            PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Date");
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Switch the pivot table layout to Outline form
            pivotTable.ShowInOutlineForm();

            // Refresh the data source and calculate the pivot values
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Save the workbook
            string outputPath = "PivotOutlineFormDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
