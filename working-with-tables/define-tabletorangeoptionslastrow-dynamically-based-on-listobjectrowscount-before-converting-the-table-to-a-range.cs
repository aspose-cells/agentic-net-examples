using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableToRangeDynamicLastRowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate the worksheet with sample data (5 columns, 15 rows)
                for (int col = 0; col < 5; col++)
                {
                    cells[0, col].PutValue(CellsHelper.ColumnIndexToName(col)); // Header
                }

                for (int row = 1; row <= 15; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        cells[row, col].PutValue(row * col);
                    }
                }

                // Add a ListObject (table) that covers the data range
                // StartRow = 0, StartColumn = 0, EndRow = 15, EndColumn = 4, hasHeaders = true
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIndex = tables.Add(0, 0, 15, 4, true);
                ListObject table = tables[tableIndex];
                table.DisplayName = "SampleTable";

                // OPTIONAL: set some table style or properties
                table.TableStyleType = TableStyleType.TableStyleMedium2;
                table.ShowTotals = true;
                table.ListColumns[4].TotalsCalculation = TotalsCalculation.Sum;

                // Determine the dynamic last row index for conversion.
                // ListObject does not expose a direct Rows.Count property, but we can derive it from the data range.
                // The data range includes the header row, so the number of data rows = DataRange.RowCount - 1.
                // The last row index (zero‑based) of the table is EndRow.
                int dynamicLastRow = table.EndRow; // This is already the zero‑based index of the last row in the table.

                // If you need to base it on the count of rows (excluding header), you could also do:
                // int dataRowsCount = table.DataRange.RowCount - 1;
                // int dynamicLastRow = table.StartRow + dataRowsCount; // same as EndRow

                // Create TableToRangeOptions with the dynamically calculated LastRow
                TableToRangeOptions options = new TableToRangeOptions
                {
                    LastRow = dynamicLastRow
                };

                // Convert the table to a range using the options
                table.ConvertToRange(options);

                // Save the workbook to verify the result
                string outputPath = "TableConvertedToRange.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Table was converted to a range using LastRow = {options.LastRow}.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}