// Title: How to add a Salesperson report filter to an Aspose.Cells pivot table using C#
// Common Searches: Aspose.Cells C# add a page (report) filter for Salesperson in a pivot table | Set a report filter field in an Aspose.Cells pivot table programmatically | Enable multiple page filters per field in Aspose.Cells pivot tables with C# | Create a pivot table from range A1:D9 and add Salesperson as a filter using Aspose.Cells | Refresh and calculate pivot data after adding a report filter in Aspose.Cells C#
// Tags: Aspose.Cells pivot table page field | C# add report filter to pivot table | salesperson filter in Excel pivot using Aspose.Cells | AllowMultipleFiltersPerField property | create pivot table from range A1:D9 Aspose.Cells | refresh pivot data Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a new workbook, fills it with sample sales data, defines the source range A1:D9, adds a pivot table at E3 named "SalesPivot", configures Product as rows, Region as columns, Amount as the data field, and adds Salesperson as a page (report filter) field. It enables multiple filters per field, refreshes and calculates the pivot, and saves the workbook as SalesPivotReport.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample sales data
            // Header row
            cells["A1"].PutValue("Salesperson");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Product");
            cells["D1"].PutValue("Amount");

            // Data rows
            string[,] data = new string[,]
            {
                { "Alice", "North", "Laptop", "1200" },
                { "Bob",   "South", "Tablet", "800"  },
                { "Alice", "North", "Phone",  "600"  },
                { "Charlie","East","Laptop", "1300" },
                { "Bob",   "South", "Phone",  "500"  },
                { "Alice", "West",  "Tablet", "700"  },
                { "Charlie","East","Phone",  "400"  },
                { "Bob",   "North","Laptop", "1100" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 2; // start from row 2 (A2)
                cells[$"A{row}"].PutValue(data[i, 0]);
                cells[$"B{row}"].PutValue(data[i, 1]);
                cells[$"C{row}"].PutValue(data[i, 2]);
                cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
            }

            // Define the source range for the pivot table (including header)
            string sourceRange = "A1:D9";

            // Add a pivot table to the worksheet at location E3
            int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            // Row field: Product
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            // Column field: Region
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            // Data field: Sum of Amount
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
            // Report filter (page field): Salesperson
            pivot.AddFieldToArea(PivotFieldType.Page, "Salesperson");

            // Optional: allow multiple filters per field (useful if you later add more filters)
            pivot.AllowMultipleFiltersPerField = true;

            // Refresh and calculate the pivot data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook to a file
            string outputPath = "SalesPivotReport.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Pivot table with report filter created successfully. File saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the pivot table:");
            Console.WriteLine(ex.Message);
        }
    }
}
