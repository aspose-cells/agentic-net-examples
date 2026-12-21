// Title: Convert an Excel ListObject to a regular range while keeping the first three rows' formatting and export as ODS using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert ListObject to range preserving row formatting | how to keep header row styles when converting an Excel table to a range with Aspose.Cells | save workbook as ODS after converting a table to a range using Aspose.Cells .NET | TableToRangeOptions example for preserving first rows style in Aspose.Cells | C# Aspose.Cells export OpenDocument Spreadsheet after table conversion
// Tags: ListObject to range conversion Aspose.Cells | retain first rows style Aspose.Cells | save workbook as ODS format Aspose.Cells | TableToRangeOptions example C# | apply bold yellow style to table rows Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableToRangePreserveFormatting
{
    // The example creates a workbook, fills a 10x5 grid, adds a ListObject (table), applies bold yellow formatting to the first three rows, converts the table to a regular range using TableToRangeOptions while preserving the formatting, and saves the result as an ODS file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate sample data (10 rows, 5 columns)
                int totalRows = 10;
                int totalCols = 5;

                // Header row
                for (int col = 0; col < totalCols; col++)
                {
                    cells[0, col].PutValue($"Header {col + 1}");
                }

                // Data rows
                for (int row = 1; row < totalRows; row++)
                {
                    for (int col = 0; col < totalCols; col++)
                    {
                        cells[row, col].PutValue($"R{row}C{col + 1}");
                    }
                }

                // 3. Add a ListObject (table) covering the data range
                int firstRow = 0;
                int firstCol = 0;
                int lastRow = totalRows - 1;
                int lastCol = totalCols - 1;

                int tableIndex = worksheet.ListObjects.Add(firstRow, firstCol, lastRow, lastCol, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                // Optional: set a name for the table if the API version supports it
                // table.Name = "SampleTable";

                // 4. Apply distinct formatting to the first three rows of the table
                Style firstThreeRowsStyle = workbook.CreateStyle();
                firstThreeRowsStyle.Font.IsBold = true;
                firstThreeRowsStyle.ForegroundColor = System.Drawing.Color.LightYellow;
                firstThreeRowsStyle.Pattern = BackgroundType.Solid;

                // Apply the style to rows 0,1,2 (relative to the table)
                for (int r = 0; r < 3; r++)
                {
                    int absoluteRow = firstRow + r;
                    for (int c = 0; c < totalCols; c++)
                    {
                        cells[absoluteRow, c].SetStyle(firstThreeRowsStyle);
                    }
                }

                // 5. Convert the table to a range while preserving the formatting of the first three rows
                TableToRangeOptions options = new TableToRangeOptions
                {
                    LastRow = lastRow // Convert the whole table
                };

                // Perform conversion
                table.ConvertToRange(options);

                // Reapply the saved style to the first three rows after conversion
                for (int r = 0; r < 3; r++)
                {
                    int absoluteRow = firstRow + r;
                    for (int c = 0; c < totalCols; c++)
                    {
                        cells[absoluteRow, c].SetStyle(firstThreeRowsStyle);
                    }
                }

                // 6. Save the workbook as an ODS file
                string outputPath = "TableConvertedToRange.ods";

                // Ensure the directory exists (optional safety)
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Ods);
                Console.WriteLine($"Workbook successfully saved as ODS: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
