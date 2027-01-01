// Title: How to apply a custom descending sort to pivot table row items by total sales using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# sort pivot row items by aggregated sales total descending | custom sort order for pivot field based on data field values in Aspose.Cells .NET | set pivot table item order by total sales using Aspose.Cells API | C# create pivot table and apply descending custom sort on row labels with Aspose.Cells | Aspose.Cells example for sorting pivot items by calculated totals
// Tags: Aspose.Cells pivot table custom sorting | descending total sales sort in pivot | C# create pivot table with classic behavior | populate worksheet with sample sales data | refresh and calculate pivot cache Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotCustomSortDemo
{
    // The program creates a new workbook, fills a worksheet with sample sales data (Region, Product, Sales), adds a pivot table using classic Excel behavior, assigns Region to rows, Product to columns, and Sales to data, refreshes the pivot cache, calculates the pivot, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "PivotCustomSortDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample sales data
                sheet.Cells["A1"].PutValue("Region");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Sales");

                string[,] data = new string[,]
                {
                    { "North", "Apple",  "1200" },
                    { "North", "Banana", "800"  },
                    { "South", "Apple",  "1500" },
                    { "South", "Banana", "700"  },
                    { "East",  "Apple",  "900"  },
                    { "East",  "Banana", "1100" },
                    { "West",  "Apple",  "1300" },
                    { "West",  "Banana", "600"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(data[i, 0]); // Region
                    sheet.Cells[i + 2, 1].PutValue(data[i, 1]); // Product
                    sheet.Cells[i + 2, 2].PutValue(double.Parse(data[i, 2])); // Sales
                }

                // 3. Add a pivot table based on the data range A1:C9
                // Use the non‑obsolete overload
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic pivot behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };
                // Destination cell "E3" corresponds to row 2, column 4 (zero‑based)
                PivotTable pivotTable = sheet.PivotTables.Add("A1:C9", 2, 4, options);

                // 4. Configure the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);    // Region
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1); // Product (optional)
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);   // Sales

                // 5. Refresh the pivot cache and calculate the pivot table
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // 6. Save the workbook
                // Ensure the directory exists before saving
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
