// Title: Save an Aspose.Cells workbook containing a pivot table as an OpenDocument Spreadsheet (ODS) in C#
// Common Searches: asp.net c# save workbook with pivot table to .ods using Aspose.Cells | export pivot table to OpenDocument format programmatically with Aspose.Cells for .NET | c# example creating a pivot table and converting the workbook to ODS | how to use SaveFormat.Ods after refreshing pivot cache in Aspose.Cells | convert Excel workbook that includes a pivot table to ODS file in C#
// Tags: Aspose.Cells ODS export | pivot table generation Aspose.Cells | C# SaveFormat.Ods usage | PivotTableCreateOptions classic mode | OpenDocument spreadsheet pivot cache

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Ods;

namespace PivotToOdsDemo
{
    // The sample creates a new workbook, populates it with product sales data, adds a pivot table using classic options, refreshes the pivot cache, applies a built‑in style, and then saves the workbook as an OpenDocument Spreadsheet (ODS) file via Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data for the pivot table
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "North", "1200" },
                    { "Apple",  "South", "1500" },
                    { "Banana", "North", "800"  },
                    { "Banana", "South", "950"  },
                    { "Cherry", "North", "400"  },
                    { "Cherry", "South", "600"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 1, 0].PutValue(data[i, 0]); // Product
                    cells[i + 1, 1].PutValue(data[i, 1]); // Region
                    cells[i + 1, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // 3. Add a pivot table based on the data range
                // Define the source range (A1:C7)
                string sourceRange = "=Sheet1!A1:C7";

                // Destination top‑left cell for the pivot table (E3)
                // Row and column indices are zero‑based
                int destRow = 2;   // Row 3 (E3)
                int destColumn = 4; // Column E

                // Create options – only IsXlsClassic is supported in this overload
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // Preserve classic behavior of the obsolete overload
                };

                // Add the pivot table; the overload returns a PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, destRow, destColumn, options);

                // Configure pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");   // Row field
                pivot.AddFieldToArea(PivotFieldType.Column, "Region"); // Column field
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");    // Data field

                // Set aggregation function for the data field
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;
                pivot.DataFields[0].Name = "Total Sales";

                // Optional: Apply a built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the pivot cache and calculate data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 4. Save the workbook as an OpenDocument Spreadsheet (ODS)
                workbook.Save("PivotTableDemo.ods", SaveFormat.Ods);

                Console.WriteLine("Workbook with pivot table saved successfully as ODS.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
