using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace CustomPivotLabelDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data.
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "North", "1200" },
                    { "Apple",  "South", "800"  },
                    { "Banana", "North", "1500" },
                    { "Banana", "South", "700"  },
                    { "Cherry", "North", "900"  },
                    { "Cherry", "South", "1100" }
                };

                int startRow = 1;
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[startRow + i, 0].PutValue(data[i, 0]); // Product
                    cells[startRow + i, 1].PutValue(data[i, 1]); // Region
                    cells[startRow + i, 2].PutValue(double.Parse(data[i, 2])); // Sales
                }

                // -----------------------------------------------------------------
                // 3. Add a pivot table.
                // -----------------------------------------------------------------
                // Define the source data range (including header)
                string sourceData = $"A1:C{data.GetLength(0) + 1}";

                // Destination top‑left cell for the pivot table (E5)
                string destCell = "E5";

                // Add the pivot table (returns the index of the newly created pivot)
                int pivotIndex = sheet.PivotTables.Add("SalesPivot", sourceData, destCell);
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Product
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                // Column field: Region
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                // Data field: Sales (sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // 4. Refresh the pivot table to apply changes.
                // -----------------------------------------------------------------
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 5. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "CustomPivotLabelDemo.xlsx";

                // Ensure the output directory exists (prevents FileNotFoundException)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");

                // -----------------------------------------------------------------
                // 6. (Optional) Display the generated pivot table preview in the console.
                // -----------------------------------------------------------------
                Console.WriteLine("\n--- Pivot Table Preview (first 10 rows) ---");

                // Convert the destination cell address to zero‑based row/column indices
                int destRow = sheet.Cells[destCell].Row;
                int destColumn = sheet.Cells[destCell].Column;

                for (int r = destRow; r < destRow + 10; r++)
                {
                    string rowText = "";
                    for (int c = destColumn; c < destColumn + 5; c++)
                    {
                        Cell cell = sheet.Cells[r, c];
                        if (cell.Type != CellValueType.IsNull)
                        {
                            rowText += cell.StringValue.PadRight(30);
                        }
                    }
                    if (!string.IsNullOrWhiteSpace(rowText))
                    {
                        Console.WriteLine(rowText);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // End of demo.
            // -----------------------------------------------------------------
        }
    }
}