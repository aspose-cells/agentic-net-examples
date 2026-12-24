using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsHyperlinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create an empty workbook; it will be filled by the LightCellsDataProvider.
                Workbook workbook = new Workbook();

                // Configure LightCells save options and attach our custom provider.
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    LightCellsDataProvider = new HyperlinkLightCellsDataProvider()
                };

                string outputPath = "HyperlinkDemo.xlsb";

                // Save the workbook using LightCells mode.
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved to {outputPath}");

                // Verify that the file exists before loading.
                if (!File.Exists(outputPath))
                {
                    Console.WriteLine($"Error: The file '{outputPath}' was not found.");
                    return;
                }

                // Load the workbook back to verify that hyperlinks were created.
                Workbook loaded = new Workbook(outputPath);
                Worksheet ws = loaded.Worksheets[0];

                Console.WriteLine("Hyperlinks found in the worksheet:");
                foreach (Hyperlink hl in ws.Hyperlinks)
                {
                    // Display the hyperlink address. Cell coordinates are optional.
                    Console.WriteLine($"Address: {hl.Address}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }

    // Custom LightCellsDataProvider that writes data and inserts hyperlinks.
    public class HyperlinkLightCellsDataProvider : LightCellsDataProvider
    {
        private int _row = -1; // Tracks the current row index.
        private int _col = -1; // Tracks the current column index within a row.

        // Indicates that string values will be gathered (required for PutValue).
        public bool IsGatherString() => true;

        // Process only the first worksheet (index 0).
        public bool StartSheet(int sheetIndex) => sheetIndex == 0;

        // Called when a new row starts; reset column counter.
        public void StartRow(Row row)
        {
            _col = -1;
        }

        // Called for each cell that will be written.
        public void StartCell(Cell cell)
        {
            int r = cell.Row;
            int c = cell.Column;

            // Write a simple visible value.
            cell.PutValue($"R{r + 1}C{c + 1}");

            // Add a hyperlink only to the first column of each row.
            if (c == 0)
            {
                // Example URL that includes the row number.
                string url = $"https://example.com/item/{r + 1}";

                // Use the worksheet's Hyperlinks collection to add the hyperlink.
                cell.Worksheet.Hyperlinks.Add(r, c, r, c, url);
            }
        }

        // Determines the next row index to process.
        // Return -1 when there are no more rows.
        public int NextRow()
        {
            // Create 5 rows (indices 0‑4).
            if (_row < 4)
            {
                _row++;
                _col = -1; // Reset column for the new row.
                return _row;
            }
            return -1; // No more rows.
        }

        // Determines the next column index within the current row.
        // Return -1 when the current row is finished.
        public int NextCell()
        {
            // Create 5 columns (indices 0‑4) per row.
            if (_col < 4)
            {
                _col++;
                return _col;
            }
            return -1; // End of columns for this row.
        }
    }
}