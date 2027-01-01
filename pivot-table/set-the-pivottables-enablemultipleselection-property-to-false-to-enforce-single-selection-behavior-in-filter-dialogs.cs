using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableMultipleSelectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output workbook
            string outputPath = "EnableMultipleSelectionDemo.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // Populate sample data for the pivot table
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Sample rows
                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "2020", "1200" },
                    { "Fruit", "Apple",  "2021", "1500" },
                    { "Fruit", "Banana", "2020", "800"  },
                    { "Fruit", "Banana", "2021", "950"  },
                    { "Vegetable", "Carrot", "2020", "600" },
                    { "Vegetable", "Carrot", "2021", "720" },
                    { "Vegetable", "Broccoli", "2020", "400" },
                    { "Vegetable", "Broccoli", "2021", "530" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
                    cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
                }

                // -------------------------------------------------
                // Create the pivot table
                // -------------------------------------------------
                // Define the source data range (including headers)
                string sourceRange = "A1:D9";

                // Destination top‑left cell for the pivot table (F3)
                // Row and column indexes are zero‑based
                int destRow = 2;   // row 3
                int destCol = 5;   // column F

                // Use the non‑obsolete overload with options
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the old overload
                    IsXlsClassic = true
                };

                // In recent Aspose.Cells versions Add returns a PivotTable directly
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, destRow, destCol, options);
                pivot.Name = "SalesPivot";

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -------------------------------------------------
                // Enforce single selection in filter dialogs
                // -------------------------------------------------
                // AllowMultipleFiltersPerField controls whether a user can select
                // multiple items in a filter dialog. Setting it to false forces
                // single‑selection.
                pivot.AllowMultipleFiltersPerField = false;

                // Verify the setting (optional console output)
                Console.WriteLine($"AllowMultipleFiltersPerField set to: {pivot.AllowMultipleFiltersPerField}");

                // Refresh and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                // Ensure the directory for the output file exists (if any)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}