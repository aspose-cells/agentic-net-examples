// Title: Convert an Excel ListObject to a normal range while preserving formatting up to the last data row and save as ODS with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert ListObject to range preserving formatting | How to save an Aspose.Cells workbook as ODS after table conversion | Using TableToRangeOptions LastRow property in Aspose.Cells .NET | Convert Excel table to range and export to OpenDocument Spreadsheet with C# | Preserve table style when converting Excel table to normal range using Aspose.Cells
// Tags: Aspose.Cells TableToRangeOptions LastRow | convert ListObject to range Aspose.Cells | preserve table formatting Aspose.Cells | save workbook as ODS Aspose.Cells | C# Excel table to range conversion | export to OpenDocument Spreadsheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableToRangeOdsDemo
{
    // The example creates a workbook, fills a worksheet with header and data rows, adds a ListObject (table), applies a built‑in table style, calculates the last data row, uses TableToRangeOptions with the LastRow setting to convert the table to a regular range while keeping its formatting, and finally saves the result as an OpenDocument Spreadsheet (ODS) file.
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

                // Populate worksheet with sample data (header + 10 rows, 5 columns)
                int totalRows = 10;
                int totalColumns = 5;

                // Header row
                for (int col = 0; col < totalColumns; col++)
                {
                    cells[0, col].PutValue($"Header{col + 1}");
                }

                // Data rows
                for (int row = 1; row <= totalRows; row++)
                {
                    for (int col = 0; col < totalColumns; col++)
                    {
                        cells[row, col].PutValue($"R{row}C{col + 1}");
                    }
                }

                // Add a table (ListObject) covering the data range
                // Table range: from first row (0) to last data row (totalRows) and columns 0..totalColumns-1
                int tableIndex = worksheet.ListObjects.Add(0, 0, totalRows, totalColumns - 1, true);
                ListObject table = worksheet.ListObjects[tableIndex];

                // Apply a built‑in table style (optional, demonstrates formatting preservation)
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // Determine the last data row index of the table.
                // Range does not expose LastRow, so calculate it from FirstRow and RowCount.
                int lastDataRow = table.DataRange.FirstRow + table.DataRange.RowCount - 1;

                // Set conversion options: convert up to the last data row while keeping formatting
                TableToRangeOptions options = new TableToRangeOptions
                {
                    LastRow = lastDataRow
                };

                // Convert the table to a normal range using the specified options
                table.ConvertToRange(options);

                // Save the workbook as an OpenDocument Spreadsheet (ODS)
                string outputPath = "TableConverted.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Table successfully converted to range and saved as ODS: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
