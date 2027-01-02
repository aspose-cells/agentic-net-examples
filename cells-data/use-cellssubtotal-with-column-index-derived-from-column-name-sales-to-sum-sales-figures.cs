using System;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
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

                // Populate sample data
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Sales");

                // Sample data rows
                string[] categories = { "North", "South", "East", "West", "North", "South", "East", "West" };
                double[] sales = { 1200.5, 850.0, 430.75, 980.25, 1500.0, 760.0, 540.0, 1120.0 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (index 1)
                    cells[row, 0].PutValue(categories[i]); // Category column (A)
                    cells[row, 1].PutValue(sales[i]);      // Sales column (B)
                }

                // Determine the column index of the "Sales" header dynamically
                int salesColumnIndex = -1;
                int headerRow = 0; // Row 0 corresponds to Excel row 1
                int maxColumn = cells.MaxDataColumn; // Scan all used columns in header row

                for (int col = 0; col <= maxColumn; col++)
                {
                    string header = cells[headerRow, col].StringValue?.Trim();
                    if (string.Equals(header, "Sales", StringComparison.OrdinalIgnoreCase))
                    {
                        salesColumnIndex = col;
                        break;
                    }
                }

                if (salesColumnIndex == -1)
                {
                    Console.WriteLine("Error: Could not find a column named \"Sales\" in the header row.");
                    return;
                }

                // Determine the last row that contains data
                int lastDataRow = cells.MaxDataRow; // Zero‑based index

                // Define the cell area that includes the header and all data rows
                CellArea area = new CellArea
                {
                    StartRow = headerRow,
                    StartColumn = 0, // Assuming data starts at column A
                    EndRow = lastDataRow,
                    EndColumn = Math.Max(salesColumnIndex, 0) // Ensure the area covers the Sales column
                };

                // Perform subtotal: group by the first column (Category) and sum the Sales column
                int groupByColumnIndex = 0; // Category column (A)
                ConsolidationFunction subtotalFunction = ConsolidationFunction.Sum;
                int[] subtotalColumns = new int[] { salesColumnIndex };

                cells.Subtotal(area, groupByColumnIndex, subtotalFunction, subtotalColumns);

                // Save the workbook to a file
                string outputPath = "SubtotalResult.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal operation completed successfully. File saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}