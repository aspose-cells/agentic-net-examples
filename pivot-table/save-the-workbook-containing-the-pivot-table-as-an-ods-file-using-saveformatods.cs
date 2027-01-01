// Title: Generate a pivot table in a C# workbook and export it to OpenDocument Spreadsheet (ODS) using Aspose.Cells
// Common Searches: how to create a pivot table and save as ODS with Aspose.Cells in C# | Aspose.Cells C# example for exporting pivot table to OpenDocument Spreadsheet | C# code to add PivotTableCreateOptions and save workbook as .ods using Aspose.Cells | saving a workbook containing a pivot cache to ODS format with Aspose.Cells | convert Excel pivot table to ODS file programmatically in .NET
// Tags: Aspose.Cells save workbook as ODS | create pivot table Aspose.Cells C# | PivotTableCreateOptions classic mode | refresh pivot cache Aspose.Cells | export OpenDocument Spreadsheet from .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableToOdsDemo
{
    // The sample creates a new workbook, fills it with sample sales data, adds a pivot table using PivotTableCreateOptions with classic behavior, configures row, column, and data fields, refreshes the pivot cache, calculates the pivot data, and finally saves the workbook as an OpenDocument Spreadsheet (ODS) file via SaveFormat.Ods.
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
                    { "Fruit", "Apple",  "2020", "1200" },
                    { "Fruit", "Apple",  "2021", "1500" },
                    { "Fruit", "Banana", "2020", "800"  },
                    { "Fruit", "Banana", "2021", "950"  },
                    { "Veg",   "Carrot", "2020", "500"  },
                    { "Veg",   "Carrot", "2021", "620"  },
                    { "Veg",   "Tomato", "2020", "700"  },
                    { "Veg",   "Tomato", "2021", "780"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
                    cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
                }

                // Define the source range for the pivot table (including headers)
                string sourceRange = $"=Sheet1!A1:D{data.GetLength(0) + 1}";

                // Destination cell for the pivot table (F3 -> row index 2, column index 5)
                int destRow = 2;
                int destColumn = 5;

                // Use the newer Add overload with PivotTableCreateOptions
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };

                // Add the pivot table and obtain the PivotTable object directly
                PivotTable pivotTable = sheet.PivotTables.Add(sourceRange, destRow, destColumn, options);

                // Configure the pivot fields
                // Row field: Category (column 0)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                // Row field: Product (column 1)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 1);
                // Column field: Year (column 2)
                pivotTable.AddFieldToArea(PivotFieldType.Column, 2);
                // Data field: Sales (column 3) – sum
                pivotTable.AddFieldToArea(PivotFieldType.Data, 3);
                pivotTable.DataFields[0].Function = ConsolidationFunction.Sum;
                pivotTable.DataFields[0].Name = "Total Sales";

                // Refresh the pivot cache (replaces the obsolete RefreshData)
                pivotTable.PivotCache.Refresh();

                // Calculate the pivot data
                pivotTable.CalculateData();

                // Save the workbook as an OpenDocument Spreadsheet (ODS) file
                string outputPath = "PivotTableDemo.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Workbook with pivot table successfully saved as ODS: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
