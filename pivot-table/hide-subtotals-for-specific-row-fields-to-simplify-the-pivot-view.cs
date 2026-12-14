// Title: Hide subtotals for a specific row field in an Aspose.Cells PivotTable (C#)
// Common Searches: Aspose.Cells C# hide subtotals for a row field in a pivot table | disable automatic subtotals for category field using Aspose.Cells .NET | programmatically remove row subtotals from an Excel pivot table with Aspose.Cells | set IsAutoSubtotals false for a pivot row field in C# | Aspose.Cells example to turn off pivot table subtotals for specific rows
// Tags: Aspose.Cells hide pivot row subtotals | C# set IsAutoSubtotals false | disable automatic pivot subtotals .NET | Excel pivot table subtotal control Aspose | pivot table row field subtotal suppression | Aspose.Cells pivot table configuration C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotHideSubtotalsDemo
{
    // The sample creates a workbook, fills it with sales data, adds a PivotTable, assigns Category and SubCategory as row fields, Year as a column field, and Sales as the data field, then disables automatic subtotals for the Category row field by setting its IsAutoSubtotals property to false, refreshes and calculates the pivot, and saves the result as PivotHideSubtotals.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Sample data rows
                string[,] data = new string[,]
                {
                    { "Electronics", "Laptop", "2020", "1200" },
                    { "Electronics", "Phone",  "2020", "800"  },
                    { "Electronics", "Laptop", "2021", "1300" },
                    { "Electronics", "Phone",  "2021", "850"  },
                    { "Furniture",   "Chair",  "2020", "150"  },
                    { "Furniture",   "Table",  "2020", "300"  },
                    { "Furniture",   "Chair",  "2021", "160"  },
                    { "Furniture",   "Table",  "2021", "320"  },
                    { "Office",      "Pen",    "2020", "20"   },
                    { "Office",      "Paper",  "2020", "45"   },
                    { "Office",      "Pen",    "2021", "22"   },
                    { "Office",      "Paper",  "2021", "48"   }
                };

                int startRow = 1; // zero‑based index (row 2 in Excel)
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        cells[startRow + i, j].PutValue(data[i, j]);
                    }
                }

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range.
                // -----------------------------------------------------------------
                // Define the source range (including headers)
                string sourceRange = $"=Sheet1!A1:D{data.GetLength(0) + 1}";
                // Destination top‑left cell for the PivotTable
                string destinationCell = "F3";

                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, destinationCell, "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // -----------------------------------------------------------------
                // 3. Configure the PivotTable fields.
                // -----------------------------------------------------------------
                // Row fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");

                // Column field
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");

                // Data field (aggregated)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: apply a style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -----------------------------------------------------------------
                // 4. Hide subtotals for a specific row field.
                //    In this example we hide subtotals for the "Category" row field.
                // -----------------------------------------------------------------
                // RowFields collection order corresponds to the order they were added.
                PivotField categoryField = pivot.RowFields[0]; // "Category"
                categoryField.IsAutoSubtotals = false; // Disable automatic subtotals

                // If you also want to hide subtotals for the second row field:
                // PivotField subCategoryField = pivot.RowFields[1];
                // subCategoryField.IsAutoSubtotals = false;

                // -----------------------------------------------------------------
                // 5. Refresh and calculate the PivotTable.
                // -----------------------------------------------------------------
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "PivotHideSubtotals.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Pivot table created and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
