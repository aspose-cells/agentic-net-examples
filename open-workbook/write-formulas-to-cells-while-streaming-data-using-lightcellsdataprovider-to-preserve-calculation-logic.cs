// Title: Stream rows and insert formulas with a custom LightCellsDataProvider when saving an XLSB workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells LightCellsDataProvider write formulas while streaming to XLSB in C# | C# example of adding multiplication and SUM formulas using LightCells API | How to set cell.Formula in a custom LightCellsDataProvider for Aspose.Cells | Streaming large Excel data with formulas using Aspose.Cells LightCellsDataProvider | Save workbook with formulas without loading full sheet into memory Aspose.Cells .NET | Custom LightCellsDataProvider to calculate grand total in XLSB file
// Tags: custom LightCellsDataProvider XLSB | insert multiplication formula LightCells | add SUM formula Aspose.Cells | streaming Excel data with formulas C# | Aspose.Cells calculate totals after streaming

using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsFormulaDemo
{
    // Custom LightCellsDataProvider to stream data and formulas
    // The sample defines a CustomLightCellsDataProvider that streams a header, five data rows, and a summary row into an XLSB workbook, writing values and formulas (quantity × price and a SUM for the grand total) via the LightCells API. The workbook is saved with XlsbSaveOptions, reloaded, formulas are calculated, and the resulting totals are displayed.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        // Define the dimensions of the data to be written
        private const int TotalRows = 7;   // Header + 5 data rows + summary row
        private const int TotalColumns = 4; // Item, Quantity, Price, Total

        private int _currentRow = -1;
        private int _currentColumn = -1;

        // Determines whether string values should be gathered (required for PutValue with strings)
        public bool IsGatherString()
        {
            return true;
        }

        // Called before processing a sheet; we only handle the first sheet (index 0)
        public bool StartSheet(int sheetIndex)
        {
            return sheetIndex == 0;
        }

        // Called before processing each row; can be used for initialization
        public void StartRow(Row row)
        {
            // No special row initialization needed
        }

        // Called before processing each cell; here we set values and formulas
        public void StartCell(Cell cell)
        {
            int row = cell.Row;       // Zero‑based row index
            int col = cell.Column;    // Zero‑based column index

            // Header row
            if (row == 0)
            {
                switch (col)
                {
                    case 0: cell.PutValue("Item"); break;
                    case 1: cell.PutValue("Quantity"); break;
                    case 2: cell.PutValue("Price"); break;
                    case 3: cell.PutValue("Total"); break;
                }
                return;
            }

            // Data rows (rows 1‑5)
            if (row >= 1 && row <= 5)
            {
                switch (col)
                {
                    case 0:
                        cell.PutValue($"Item {row}");
                        break;
                    case 1:
                        // Quantity: simple integer value
                        cell.PutValue(row * 2);
                        break;
                    case 2:
                        // Price: double value
                        cell.PutValue(row * 10.0);
                        break;
                    case 3:
                        // Formula: Quantity * Price
                        // Excel rows are 1‑based, so add 1 to row index
                        cell.Formula = $"=B{row + 1}*C{row + 1}";
                        break;
                }
                return;
            }

            // Summary row (row 6)
            if (row == 6)
            {
                if (col == 0)
                {
                    cell.PutValue("Grand Total");
                }
                else if (col == 3)
                {
                    // Sum of Total column (D2:D6)
                    cell.Formula = $"=SUM(D2:D6)";
                }
                // Other cells remain empty
                return;
            }

            // Any extra cells beyond defined columns are left untouched
        }

        // Returns the next row index to process; -1 signals completion
        public int NextRow()
        {
            _currentRow++;
            if (_currentRow >= TotalRows)
            {
                return -1; // No more rows
            }

            // Reset column pointer for the new row
            _currentColumn = -1;
            return _currentRow;
        }

        // Returns the next column index within the current row; -1 signals end of row
        public int NextCell()
        {
            _currentColumn++;
            if (_currentColumn >= TotalColumns)
            {
                return -1; // End of columns for this row
            }
            return _currentColumn;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create an empty workbook; we will populate it via LightCellsDataProvider
                Workbook workbook = new Workbook();

                // Configure XlsbSaveOptions to use our custom LightCellsDataProvider
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    LightCellsDataProvider = new CustomLightCellsDataProvider()
                };

                // Define output file path
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "LightCellsFormulaDemo.xlsb");

                // Save the workbook using LightCells streaming; this triggers our provider
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved to: {outputPath}");

                // Load the saved workbook to verify that formulas were written correctly
                Workbook loadedWorkbook = new Workbook(outputPath);

                // Calculate all formulas in the workbook
                loadedWorkbook.CalculateFormula();

                // Access the worksheet and display some results
                Worksheet ws = loadedWorkbook.Worksheets[0];
                Cells cells = ws.Cells;

                Console.WriteLine("\n--- Sample Data ---");
                for (int r = 1; r <= 5; r++) // Data rows
                {
                    string item = cells[r, 0].StringValue;
                    double quantity = cells[r, 1].DoubleValue;
                    double price = cells[r, 2].DoubleValue;
                    double total = cells[r, 3].DoubleValue; // Calculated by formula
                    Console.WriteLine($"{item}: Qty={quantity}, Price={price:C}, Total={total:C}");
                }

                // Display the grand total from the summary row
                double grandTotal = cells[6, 3].DoubleValue;
                Console.WriteLine($"\nGrand Total (calculated): {grandTotal:C}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
