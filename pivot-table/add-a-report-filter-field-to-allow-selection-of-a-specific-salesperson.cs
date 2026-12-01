// Title: Create a salesperson report filter (page field) in an Excel pivot table using Aspose.Cells for .NET (C#)
// Common Searches: how to add a page field to a pivot table with Aspose.Cells in C# | Aspose.Cells C# set report filter for salesperson column in pivot table | generate separate report filter pages for each salesperson using Aspose.Cells | C# code to create a pivot table with salesperson filter and sum sales using Aspose.Cells | disable multiple filters per field in an Aspose.Cells pivot table
// Tags: Aspose.Cells add page field pivot table | C# pivot table report filter Aspose.Cells | Aspose.Cells set salesperson filter | Excel pivot table sum data field Aspose.Cells | Aspose.Cells disable multiple filters per field

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a new workbook, populates it with sales data, defines a source range, adds a pivot table, assigns the Salesperson column as a report filter (page field), sets Region as a row field, sums the Sales column as a data field, disables multiple filters per field, refreshes and calculates the pivot, displays a separate report filter page for each salesperson, and saves the result as an XLSX file.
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
            cells["C1"].PutValue("Sales");

            // Data rows
            string[,] data = new string[,]
            {
                { "Alice", "North", "1200" },
                { "Bob",   "South", "1500" },
                { "Alice", "East",  "800"  },
                { "Charlie","North","950"  },
                { "Bob",   "West",  "1100" },
                { "Charlie","South","1300" },
                { "Alice", "West",  "700"  },
                { "Bob",   "East",  "1150" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                cells[i + 2, 0].PutValue(data[i, 0]); // Salesperson
                cells[i + 2, 1].PutValue(data[i, 1]); // Region
                cells[i + 2, 2].PutValue(double.Parse(data[i, 2])); // Sales
            }

            // Define the source data range for the pivot table
            string sourceRange = $"A1:C{data.GetLength(0) + 1}";

            // Add a pivot table to the worksheet
            // Destination top-left cell for the pivot table is E3
            int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            // Add Salesperson as a Report Filter (Page Field)
            pivot.AddFieldToArea(PivotFieldType.Page, "Salesperson");

            // Add Region as a Row field
            pivot.AddFieldToArea(PivotFieldType.Row, "Region");

            // Add Sales as a Data field (sum)
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Optional: allow multiple filters per field (not required for a single filter)
            pivot.AllowMultipleFiltersPerField = false;

            // Refresh and calculate the pivot table data
            pivot.RefreshData();
            pivot.CalculateData();

            // Show the report filter page for the Salesperson field (demonstrates API usage)
            // This will generate separate pages for each salesperson when the workbook is opened in Excel.
            foreach (PivotField pageField in pivot.PageFields)
            {
                pivot.ShowReportFilterPage(pageField);
            }

            // Save the workbook to a file
            string outputPath = "SalesPivotReportFilter.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the pivot table:");
            Console.WriteLine(ex.Message);
        }
    }
}
