// Title: Enable automatic formatting for a newly created PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set PivotTable.IsAutoFormat to true when adding a pivot table | How to apply the default table style to a pivot table created with Aspose.Cells | C# code to enable auto formatting for a pivot table in an Excel workbook using Aspose.Cells | Create a pivot table with automatic visual styling in Aspose.Cells for .NET | Set PivotTableAutoFormatType to Table1 in an Aspose.Cells C# example
// Tags: Aspose.Cells enable pivot table auto format | PivotTable.IsAutoFormat property C# | PivotTableAutoFormatType Table1 Aspose.Cells | create pivot table with default style .NET | auto format pivot table during creation C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableAutoFormatDemo
{
    // The example creates a new workbook, fills it with sample sales data, adds a PivotTable on Sheet1, enables automatic formatting by setting IsAutoFormat to true and choosing the Table1 style, refreshes and calculates the pivot data, and saves the file as PivotTableAutoFormatDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                using (Workbook workbook = new Workbook())
                {
                    // Get the first worksheet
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
                        { "Furniture",   "Table",  "2021", "300"  }
                    };

                    for (int i = 0; i < data.GetLength(0); i++)
                    {
                        for (int j = 0; j < data.GetLength(1); j++)
                        {
                            cells[i + 1, j].PutValue(data[i, j]);
                        }
                    }

                    // Define the source range for the pivot table
                    string sourceRange = "=Sheet1!A1:D7";

                    // Add a pivot table to the worksheet
                    // Destination top‑left cell is E2, pivot table name is "SalesPivot"
                    int pivotIndex = sheet.PivotTables.Add(sourceRange, "E2", "SalesPivot");
                    PivotTable pivot = sheet.PivotTables[pivotIndex];

                    // Add fields to the pivot table
                    // Row area: Category
                    // Column area: Year
                    // Data area: Sales (sum)
                    // Optional: Product as a row sub‑field
                    pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                    pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                    pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                    pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                    // Enable automatic formatting
                    pivot.IsAutoFormat = true;

                    // Optionally set a specific auto‑format type (Table1 is the default style)
                    pivot.AutoFormatType = PivotTableAutoFormatType.Table1;

                    // Refresh and calculate the pivot data
                    pivot.RefreshData();
                    pivot.CalculateData();

                    // Save the workbook to a file
                    string outputPath = "PivotTableAutoFormatDemo.xlsx";
                    workbook.Save(outputPath);

                    Console.WriteLine($"Pivot table created and saved successfully to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the pivot table:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
