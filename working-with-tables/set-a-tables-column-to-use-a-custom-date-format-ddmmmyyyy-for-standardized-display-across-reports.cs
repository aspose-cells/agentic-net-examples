using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

// Alias to avoid conflict with System.Range
using AsposeRange = Aspose.Cells.Range;

namespace SetTableColumnDateFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load an existing workbook; if it does not exist, create a sample one.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbook();
                try
                {
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the first table (ListObject) in the worksheet.
            // If no table exists, create one covering the used range.
            ListObject table = null;
            if (worksheet.ListObjects.Count > 0)
            {
                table = worksheet.ListObjects[0];
                Console.WriteLine($"Found existing table \"{table.DisplayName}\".");
            }
            else
            {
                Console.WriteLine("No table found. Creating a new table on the used range.");
                // Determine the used range and add a table over it.
                AsposeRange usedRange = worksheet.Cells.MaxDisplayRange;
                int firstRow = usedRange.FirstRow;
                int firstColumn = usedRange.FirstColumn;
                int totalRows = usedRange.RowCount;
                int totalColumns = usedRange.ColumnCount;

                // Ensure there is at least one row of data.
                if (totalRows < 2 || totalColumns < 1)
                {
                    Console.WriteLine("Insufficient data to create a table.");
                    return;
                }

                // Add the table.
                int tableIndex = worksheet.ListObjects.Add(
                    firstRow,
                    firstColumn,
                    firstRow + totalRows - 1,
                    firstColumn + totalColumns - 1,
                    true);
                table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "SampleTable";
                Console.WriteLine($"Created table \"{table.DisplayName}\" covering range {firstRow},{firstColumn}:{firstRow + totalRows - 1},{firstColumn + totalColumns - 1}.");
            }

            // Choose which column to format. Here we use the first column (index 0).
            int targetColumnIndex = 0;
            if (targetColumnIndex >= table.ListColumns.Count)
            {
                Console.WriteLine($"The table does not have a column at index {targetColumnIndex}.");
                return;
            }

            // Create a style with the desired custom date format.
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Custom = "dd-MMM-yyyy";

            // Apply the style to the data cells of the selected column (excluding the header).
            ListColumn column = table.ListColumns[targetColumnIndex];
            AsposeRange columnRange = column.Range;
            if (columnRange == null)
            {
                Console.WriteLine("The selected column has no range.");
                return;
            }

            // Apply style to each data cell (skip header row).
            for (int r = columnRange.FirstRow + 1; r < columnRange.FirstRow + columnRange.RowCount; r++)
            {
                Cell cell = worksheet.Cells[r, columnRange.FirstColumn];
                cell.SetStyle(dateStyle);
            }
            Console.WriteLine($"Applied custom date format \"dd-MMM-yyyy\" to column \"{column.Name}\".");

            // Optionally, also format the header cell to keep consistency.
            Cell header = worksheet.Cells[columnRange.FirstRow, columnRange.FirstColumn];
            header.SetStyle(dateStyle);

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated format to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data suitable for demonstrating table creation.
        /// </summary>
        /// <returns>A Workbook instance containing sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("Date");
            cells["B1"].PutValue("Value");

            // Sample dates and numbers
            DateTime startDate = new DateTime(2023, 1, 1);
            for (int i = 0; i < 10; i++)
            {
                cells[i + 1, 0].PutValue(startDate.AddDays(i)); // Column A: dates
                cells[i + 1, 1].PutValue(i * 10 + 5);          // Column B: numeric values
            }

            // Add a table over the data range (A1:B11)
            int firstRow = 0, firstColumn = 0, lastRow = 10, lastColumn = 1;
            int tableIdx = ws.ListObjects.Add(firstRow, firstColumn, lastRow, lastColumn, true);
            ListObject table = ws.ListObjects[tableIdx];
            table.DisplayName = "SampleTable";
            table.ShowHeaderRow = true; // Show header row
            // Note: ShowTotalRow property is not available in this version; omitted.

            return wb;
        }
    }
}