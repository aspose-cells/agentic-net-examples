using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace DeleteTableRowByPrimaryKey
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            const string tableName = "Table1";
            const string primaryKeyColumnName = "Id";
            const string targetPrimaryKeyValue = "12345";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Locate the table (ListObject) by its display name.
                ListObject? table = null;
                foreach (ListObject lo in worksheet.ListObjects)
                {
                    string? loName = lo.DisplayName;
                    if (!string.IsNullOrEmpty(loName) &&
                        string.Equals(loName, tableName, StringComparison.OrdinalIgnoreCase))
                    {
                        table = lo;
                        break;
                    }
                }

                // If not found by name, use the first table in the worksheet.
                if (table == null && worksheet.ListObjects.Count > 0)
                {
                    table = worksheet.ListObjects[0];
                }

                if (table == null)
                {
                    Console.WriteLine($"Table \"{tableName}\" not found in the worksheet.");
                    return;
                }

                // Determine the header row (the row just above the data range).
                AsposeRange dataRange = table.DataRange;
                int headerRow = dataRange.FirstRow - 1;
                int startRow = dataRange.FirstRow;
                int rowCount = dataRange.RowCount;

                // Locate the primary‑key column index within the table.
                int pkColumnIndex = -1;
                for (int col = dataRange.FirstColumn; col < dataRange.FirstColumn + dataRange.ColumnCount; col++)
                {
                    if (string.Equals(worksheet.Cells[headerRow, col].StringValue,
                                      primaryKeyColumnName,
                                      StringComparison.OrdinalIgnoreCase))
                    {
                        pkColumnIndex = col;
                        break;
                    }
                }

                if (pkColumnIndex == -1)
                {
                    Console.WriteLine($"Primary key column \"{primaryKeyColumnName}\" not found in table \"{tableName}\".");
                    return;
                }

                bool rowDeleted = false;

                // Scan each data row to locate the target primary key value.
                for (int i = 0; i < rowCount; i++)
                {
                    int currentRow = startRow + i;
                    Cell pkCell = worksheet.Cells[currentRow, pkColumnIndex];

                    if (pkCell.StringValue.Equals(targetPrimaryKeyValue, StringComparison.OrdinalIgnoreCase))
                    {
                        // Delete the entire row; the table adjusts automatically.
                        worksheet.Cells.Rows.RemoveAt(currentRow);
                        Console.WriteLine($"Row with primary key \"{targetPrimaryKeyValue}\" deleted.");
                        rowDeleted = true;
                        break;
                    }
                }

                if (!rowDeleted)
                {
                    Console.WriteLine($"No row with primary key \"{targetPrimaryKeyValue}\" was found in table \"{tableName}\".");
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}