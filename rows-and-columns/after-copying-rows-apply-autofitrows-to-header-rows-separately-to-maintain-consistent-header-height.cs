using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace AutoFitRowsAfterCopy
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output workbook (Desktop folder)
            string outputPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                "AutoFitRowsAfterCopy.xlsx");

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // 1. Populate header row (row 0)
                // -------------------------------------------------
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Description");

                // Apply a style to header for visual distinction
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;

                // Set the style for each header cell (columns A‑C)
                for (int col = 0; col <= 2; col++)
                {
                    cells[0, col].SetStyle(headerStyle);
                }

                // -------------------------------------------------
                // 2. Populate some data rows (rows 1‑4)
                // -------------------------------------------------
                for (int i = 1; i <= 4; i++)
                {
                    cells[i, 0].PutValue(i); // ID
                    cells[i, 1].PutValue($"Item {i}");
                    // Long description to cause row height variation
                    cells[i, 2].PutValue(
                        $"This is a detailed description for item {i}. It may contain multiple sentences and line breaks.\nSecond line of description.");

                    // Enable text wrap so AutoFitRows can consider line breaks
                    Style wrapStyle = workbook.CreateStyle();
                    wrapStyle.IsTextWrapped = true;
                    cells[i, 2].SetStyle(wrapStyle);
                }

                // -------------------------------------------------
                // 3. Copy rows 1‑4 to rows 6‑9 (leaving a blank row at 5)
                // -------------------------------------------------
                int sourceStartRow = 1;
                int destinationStartRow = 6;
                int rowsToCopy = 4;

                // In some Aspose.Cells versions CopyRow requires the source Cells object.
                for (int offset = 0; offset < rowsToCopy; offset++)
                {
                    int srcRow = sourceStartRow + offset;
                    int destRow = destinationStartRow + offset;
                    cells.CopyRow(cells, srcRow, destRow);
                }

                // -------------------------------------------------
                // 4. AutoFit header row separately to keep its height consistent
                // -------------------------------------------------
                sheet.AutoFitRows(0, 0);

                // -------------------------------------------------
                // 5. AutoFit the rest of the rows (excluding header)
                // -------------------------------------------------
                int lastRow = sheet.Cells.MaxDataRow;
                if (lastRow >= 1)
                {
                    sheet.AutoFitRows(1, lastRow);
                }

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}