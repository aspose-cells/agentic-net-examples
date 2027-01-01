// Title: Enable automatic formatting for a newly created pivot table using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable auto format on pivot table during creation | how to apply default visual style to a pivot table with Aspose.Cells .NET | C# code sample for setting IsAutoFormat property on Aspose.Cells pivot table | create pivot table with built‑in style using Aspose.Cells for .NET | Aspose.Cells pivot table auto formatting example for Excel workbook
// Tags: Aspose.Cells pivot table auto format | C# set IsAutoFormat property | default pivot table style Aspose.Cells | create pivot table with built‑in visual style | refresh and calculate pivot data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableAutoFormatDemo
{
    // This C# example creates a workbook, populates it with sample sales data, adds a pivot table, enables the IsAutoFormat flag to apply Excel's built‑in visual styling, refreshes and calculates the pivot data, and saves the file as PivotTableAutoFormatDemo.xlsx.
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
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Electronics", "Laptop", "2020", "1200" },
                    { "Electronics", "Phone",  "2020", "800"  },
                    { "Furniture",   "Chair",  "2020", "150"  },
                    { "Electronics", "Laptop", "2021", "1300" },
                    { "Electronics", "Phone",  "2021", "850"  },
                    { "Furniture",   "Table",  "2021", "300"  },
                    { "Furniture",   "Chair",  "2022", "160"  },
                    { "Electronics", "Tablet", "2022", "500"  }
                };

                int startRow = 1; // zero‑based index (row 2 in Excel)
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        cells[startRow + i, j].PutValue(data[i, j]);
                    }
                }

                // Define the source range for the pivot table (including headers)
                string sourceRange = $"=Sheet1!A1:D{data.GetLength(0) + 1}";

                // Add a pivot table to the worksheet
                // Destination top‑left cell is E3 (zero‑based: row 2, column 4)
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row area: Category
                // Column area: Year
                // Data area: Sales (sum)
                // Optional: Product as a row sub‑field
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Enable automatic formatting and choose a default style
                // This applies Excel's built‑in visual styling to the pivot table
                pivot.IsAutoFormat = true; // Turn on auto‑formatting
                // Optionally set a specific auto‑format type (e.g., Report6)
                // pivot.AutoFormatType = PivotTableAutoFormatType.Report6;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTableAutoFormatDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
