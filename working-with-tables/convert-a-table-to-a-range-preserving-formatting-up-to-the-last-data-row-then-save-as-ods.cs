using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableToRangeToOds
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook file (if you have an existing file with a table, set the path here)
            string inputPath = "input.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    // Create a sample workbook with a table because the input file does not exist
                    workbook = CreateSampleWorkbookWithTable();
                    Console.WriteLine("Created a sample workbook with a table.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // Assume the first worksheet contains the table we want to convert
            Worksheet worksheet = workbook.Worksheets[0];
            ListObjectCollection tables = worksheet.ListObjects;

            if (tables.Count == 0)
            {
                Console.WriteLine("No tables found in the worksheet. Exiting.");
                return;
            }

            // Use the first table for demonstration
            ListObject table = tables[0];
            // Some versions of Aspose.Cells expose the table name via DisplayName; fall back if unavailable
            string tableName = string.Empty;
            try
            {
                tableName = table.DisplayName;
            }
            catch
            {
                tableName = "Table";
            }
            Console.WriteLine($"Processing table '{tableName}'.");

            // Determine the last data row index (zero‑based). 
            // DataRange includes the header row; we want the last row that contains data.
            int lastDataRow = table.DataRange.FirstRow + table.DataRange.RowCount - 1;

            // Prepare conversion options – preserve formatting up to the last data row
            TableToRangeOptions options = new TableToRangeOptions
            {
                LastRow = lastDataRow
            };

            try
            {
                // Convert the table to a normal range. Formatting (styles, colors, borders) is retained.
                table.ConvertToRange(options);
                Console.WriteLine("Table converted to range preserving formatting.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error converting table to range: {ex.Message}");
                return;
            }

            // Save the workbook as OpenDocument Spreadsheet (ODS)
            string outputPath = "output.ods";
            try
            {
                workbook.Save(outputPath, SaveFormat.Ods);
                Console.WriteLine($"Workbook saved as ODS to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save ODS file: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a table with some data and formatting.
        /// </summary>
        private static Workbook CreateSampleWorkbookWithTable()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate header
            cells[0, 0].PutValue("ID");
            cells[0, 1].PutValue("Name");
            cells[0, 2].PutValue("Quantity");
            cells[0, 3].PutValue("Price");

            // Populate sample data rows
            for (int row = 1; row <= 9; row++)
            {
                cells[row, 0].PutValue(row);                         // ID
                cells[row, 1].PutValue($"Item {row}");               // Name
                cells[row, 2].PutValue(row * 10);                    // Quantity
                cells[row, 3].PutValue(row * 1.5);                   // Price
            }

            // Add a table (ListObject) covering the data range including header
            int firstRow = 0, firstColumn = 0, lastRow = 9, lastColumn = 3;
            int tableIndex = ws.ListObjects.Add(firstRow, firstColumn, lastRow, lastColumn, true);
            ListObject table = ws.ListObjects[tableIndex];
            table.DisplayName = "SampleTable";

            // Apply a built‑in table style to demonstrate formatting preservation
            table.TableStyleType = TableStyleType.TableStyleMedium9;

            // Enable totals row and set a simple total calculation
            table.ShowTotals = true;
            table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum;        // Quantity sum
            table.ListColumns[3].TotalsCalculation = TotalsCalculation.Average;   // Price average

            return wb;
        }
    }
}