// Title: Generate a sales‑by‑region pivot table in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create pivot table with rows for Region and columns for Product | How to set pivot table source range and destination cell using Aspose.Cells in .NET | Summarize sales data by region with a pivot table using Aspose.Cells for C# | Apply built‑in PivotTableStyleMedium9 to a pivot table in Aspose.Cells | Refresh and calculate pivot table data programmatically with Aspose.Cells C#
// Tags: Aspose.Cells pivot table creation C# | region row field Aspose.Cells | product column field Aspose.Cells | sales sum data field Aspose.Cells | define pivot source range Aspose.Cells | set pivot destination cell Aspose.Cells | use PivotTableStyleMedium9 Aspose.Cells | programmatic pivot refresh Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableExample
{
    // The example loads an existing workbook or creates one with sample sales data, determines the used data range, adds a pivot table at cell F5, places 'Region' in the row area, 'Product' in the column area, and 'Sales' as a summed data field, applies the PivotTableStyleMedium9 style, refreshes and calculates the pivot, and saves the workbook as SalesByRegionPivot.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputFile = "SalesData.xlsx";
            string outputFile = "SalesByRegionPivot.xlsx";

            Workbook workbook = null;

            // ------------------------------------------------------------
            // Load existing workbook or create a new one with sample data
            // ------------------------------------------------------------
            if (File.Exists(inputFile))
            {
                try
                {
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook \"{inputFile}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a workbook with sample sales data.");

                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Date");
                cells["D1"].PutValue("Sales");

                // Sample data rows
                object[,] data = new object[,]
                {
                    { "North", "Widget",   new DateTime(2023, 1, 15), 1200 },
                    { "South", "Gadget",   new DateTime(2023, 1, 20),  850 },
                    { "East",  "Widget",   new DateTime(2023, 2, 5),  970 },
                    { "West",  "Gadget",   new DateTime(2023, 2, 12), 660 },
                    { "North", "Gadget",   new DateTime(2023, 3, 3),  430 },
                    { "South", "Widget",   new DateTime(2023, 3, 8), 1150 },
                    { "East",  "Gadget",   new DateTime(2023, 4, 1),  720 },
                    { "West",  "Widget",   new DateTime(2023, 4, 15), 980 }
                };

                // Populate the worksheet with the sample data
                for (int r = 0; r < data.GetLength(0); r++)
                {
                    for (int c = 0; c < data.GetLength(1); c++)
                    {
                        cells[r + 1, c].PutValue(data[r, c]);
                    }
                }

                // Save the sample data workbook for reference (optional)
                try
                {
                    workbook.Save(inputFile);
                    Console.WriteLine($"Sample data workbook saved as \"{inputFile}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample data workbook: {ex.Message}");
                    // Continue – the workbook is still in memory
                }
            }

            // ------------------------------------------------------------
            // Create the pivot table that summarizes sales by region
            // ------------------------------------------------------------
            try
            {
                Worksheet dataSheet = workbook.Worksheets[0];
                // Determine the used range that contains the source data
                int maxRow = dataSheet.Cells.MaxDataRow;
                int maxCol = dataSheet.Cells.MaxDataColumn;
                string sourceRange = $"=Sheet1!A1:{CellIndexToName(maxRow, maxCol)}";

                // Destination cell for the pivot table
                string destinationCell = "F5";

                // Add the pivot table to the worksheet
                PivotTableCollection pivotTables = dataSheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, destinationCell, "SalesByRegionPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // --------------------------------------------------------
                // Configure fields:
                //   Row   -> Region
                //   Column-> Product
                //   Data  -> Sales (summed)
                // --------------------------------------------------------
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: set a built‑in style for better readability
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Ensure the pivot table is refreshed and calculated
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook with the pivot table
                workbook.Save(outputFile);
                Console.WriteLine($"Pivot table created and workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while creating the pivot table: {ex.Message}");
                return;
            }
        }

        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            // Convert column index to letters
            string columnName = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Row index is zero‑based; Excel rows start at 1
            int rowNumber = rowIndex + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}
