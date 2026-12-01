// Title: How to retain custom number format and font color on Excel cells after refreshing data with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# keep custom number format after updating cell values | preserve cell font color when modifying worksheet data using Aspose.Cells | maintain percentage style on refreshed Excel data with Aspose.Cells .NET | apply StyleFlag to prevent formatting loss during data refresh in Aspose.Cells | C# Aspose.Cells refresh worksheet values without losing custom styles
// Tags: preserve cell formatting after data refresh Aspose.Cells | custom number format retention C# Aspose.Cells | font color preservation on refreshed cells Aspose.Cells | StyleFlag NumberFormat FontColor usage Aspose.Cells | Excel workbook refresh without losing styles .NET

using System;
using System.Drawing;
using Aspose.Cells;

namespace PreserveFormattingAfterRefresh
{
    // The example creates a workbook, adds a Product‑Sales table, applies a custom percentage format ("0.00%") and blue font color to the Sales column using a Style and StyleFlag, then simulates a data refresh by overwriting the sales values, recalculates formulas, and verifies that the custom number format and font color remain unchanged before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be created/processed
            const string outputPath = "PreserveFormattingAfterRefresh_Output.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Sales");

                // Sample data
                string[] products = { "Apple", "Banana", "Cherry", "Date" };
                double[] sales = { 0.1234, 0.5678, 0.9101, 0.1121 }; // values as fractions (will be shown as percentages)

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 2, 0].PutValue(products[i]); // Column A
                    cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // ------------------------------------------------------------
                // 2. Apply custom number format and font color to the Sales column
                // ------------------------------------------------------------
                // Create a style with a custom number format (percentage with two decimals)
                // and a blue font color.
                Style percentStyle = workbook.CreateStyle();
                percentStyle.Custom = "0.00%";               // Custom number format
                percentStyle.Font.Color = Color.Blue;       // Font color

                // Apply the style to the entire Sales column (B2:B5)
                StyleFlag styleFlag = new StyleFlag
                {
                    NumberFormat = true,
                    FontColor = true
                };
                cells.CreateRange("B2:B5").ApplyStyle(percentStyle, styleFlag);

                Console.WriteLine("Initial data and formatting applied:");
                PrintColumnValues(cells, "B", 2, 5);

                // ------------------------------------------------------------
                // 3. Simulate a data refresh: modify the source data values
                // ------------------------------------------------------------
                // In a real scenario this could be a PivotTable.RefreshData() call,
                // but for demonstration we simply change the underlying values.
                double[] newSales = { 0.2222, 0.3333, 0.4444, 0.5555 };
                for (int i = 0; i < newSales.Length; i++)
                {
                    cells[i + 2, 1].PutValue(newSales[i]); // Update Column B values
                }

                // Recalculate formulas (if any) in the workbook
                workbook.CalculateFormula();

                Console.WriteLine("\nAfter data refresh (values changed):");
                PrintColumnValues(cells, "B", 2, 5);

                // ------------------------------------------------------------
                // 4. Verify that the custom formatting and font color are still intact
                // ------------------------------------------------------------
                // Retrieve the style of one of the refreshed cells (e.g., B2)
                Style refreshedStyle = cells["B2"].GetStyle();

                Console.WriteLine("\nVerification of preserved formatting on cell B2:");
                Console.WriteLine($"Custom Number Format : {(string.IsNullOrEmpty(refreshedStyle.Custom) ? "(none)" : refreshedStyle.Custom)}");
                Console.WriteLine($"Font Color (ARGB)    : {refreshedStyle.Font.Color.ToArgb():X8}");

                // ------------------------------------------------------------
                // 5. Save the workbook so the result can be inspected manually
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="cells">The Cells collection.</param>
        /// <param name="columnLetter">Column letter (e.g., "B").</param>
        /// <param name="startRow">1‑based start row index.</param>
        /// <param name="endRow">1‑based end row index.</param>
        private static void PrintColumnValues(Cells cells, string columnLetter, int startRow, int endRow)
        {
            for (int row = startRow; row <= endRow; row++)
            {
                string address = $"{columnLetter}{row}";
                Cell cell = cells[address];
                // StringValue respects the cell's number format, which is what we want to display.
                Console.WriteLine($"{address}: {cell.StringValue}");
            }
        }
    }
}
