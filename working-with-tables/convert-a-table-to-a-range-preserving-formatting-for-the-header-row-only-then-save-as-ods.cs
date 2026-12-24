using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableToRangeHeaderPreserve
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Define the size of the sample data (5 columns, 10 rows including header)
                int totalRows = 10;   // including header row
                int totalCols = 5;

                // 3. Populate header row with text
                for (int col = 0; col < totalCols; col++)
                {
                    cells[0, col].PutValue($"Header{col + 1}");
                }

                // 4. Apply a distinct style to the header row (bold + light gray background)
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;

                for (int col = 0; col < totalCols; col++)
                {
                    cells[0, col].SetStyle(headerStyle);
                }

                // 5. Fill the rest of the data rows with sample values
                for (int row = 1; row < totalRows; row++)
                {
                    for (int col = 0; col < totalCols; col++)
                    {
                        cells[row, col].PutValue($"R{row}C{col + 1}");
                    }
                }

                // 6. Add a ListObject (table) that covers the data range
                ListObjectCollection tables = sheet.ListObjects;
                int tableIndex = tables.Add(0, 0, totalRows - 1, totalCols - 1, true);
                ListObject table = tables[tableIndex];
                table.TableStyleType = TableStyleType.TableStyleMedium2; // optional visual style

                // 7. Preserve the header row style before converting the table to a range
                Style[] savedHeaderStyles = new Style[totalCols];
                for (int col = 0; col < totalCols; col++)
                {
                    // GetStyle returns a copy of the cell's style, suitable for later reapplication
                    savedHeaderStyles[col] = cells[0, col].GetStyle();
                }

                // 8. Convert the table to a normal range
                TableToRangeOptions options = new TableToRangeOptions(); // default options
                table.ConvertToRange(options);

                // 9. Reapply the saved header style to the first row (header) after conversion
                for (int col = 0; col < totalCols; col++)
                {
                    cells[0, col].SetStyle(savedHeaderStyles[col]);
                }

                // 10. Save the workbook as an ODS file
                string outputPath = "TableToRangeHeaderPreserved.ods";

                // Ensure the directory exists (prevent FileNotFoundException for path issues)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (string.IsNullOrEmpty(outputDir))
                {
                    outputDir = Directory.GetCurrentDirectory();
                }
                if (!Directory.Exists(outputDir))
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