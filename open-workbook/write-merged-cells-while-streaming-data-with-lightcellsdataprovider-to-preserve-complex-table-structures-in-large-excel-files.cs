using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsMergedCellsDemo
{
    // Custom LightCellsDataProvider that streams data and creates a merged header row
    public class MergedCellLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _worksheet;
        private readonly int _totalRows;
        private readonly int _totalColumns;

        private int _currentRow = 0;
        private int _currentColumn = 0;

        public MergedCellLightCellsDataProvider(Worksheet worksheet, int totalRows, int totalColumns)
        {
            _worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
            if (totalRows <= 0) throw new ArgumentOutOfRangeException(nameof(totalRows));
            if (totalColumns <= 0) throw new ArgumentOutOfRangeException(nameof(totalColumns));

            _totalRows = totalRows;
            _totalColumns = totalColumns;
        }

        // Indicates whether string values should be gathered (required for LightCells mode)
        public bool IsGatherString()
        {
            return true;
        }

        // Returns the next row index to process or -1 when all rows are processed
        public int NextRow()
        {
            if (_currentRow < _totalRows)
            {
                // Reset column index for the new row
                _currentColumn = 0;
                return _currentRow++;
            }

            // No more rows
            return -1;
        }

        // Returns the next column index within the current row or -1 when the row is finished
        public int NextCell()
        {
            if (_currentColumn < _totalColumns)
            {
                return _currentColumn++;
            }

            // End of the current row
            return -1;
        }

        // Called when a new row starts – not needed for this demo
        public void StartRow(Row row)
        {
            // No special row initialization required
        }

        // Called for each cell that LightCells iterates over
        public void StartCell(Cell cell)
        {
            int row = cell.Row;
            int col = cell.Column;

            // First row (row index 0) will contain a merged title spanning the first 4 columns
            if (row == 0 && col == 0)
            {
                cell.PutValue("Large Report Title");
                // Merge cells A1:D1 (0‑based indices)
                _worksheet.Cells.Merge(0, 0, 1, 4);
            }
            else
            {
                // Populate the rest of the sheet with sample data
                cell.PutValue($"R{row}_C{col}");
            }
        }

        // Determines whether the provider should process the given sheet (only the first sheet)
        public bool StartSheet(int sheetIndex)
        {
            return sheetIndex == 0;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path where the generated workbook will be saved
            string outputPath = "MergedCellsLightCellsDemo.xlsx";

            // Create a new workbook and obtain its first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the size of the data to stream (e.g., 10,000 rows × 5 columns)
            int rowsToGenerate = 10000;
            int columnsToGenerate = 5;

            // Configure OoxmlSaveOptions to use LightCells mode with our custom provider
            OoxmlSaveOptions saveOptions = new OoxmlSaveOptions
            {
                LightCellsDataProvider = new MergedCellLightCellsDataProvider(worksheet, rowsToGenerate, columnsToGenerate)
            };

            // Save the workbook using the LightCells streaming approach
            try
            {
                using (MemoryStream stream = new MemoryStream())
                {
                    workbook.Save(stream, saveOptions);
                    // Ensure the directory for the output file exists
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }
                    // Write the stream to a physical file
                    File.WriteAllBytes(outputPath, stream.ToArray());
                }

                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the workbook:");
                Console.WriteLine(ex.Message);
            }

            // Optional verification: reopen the file and display a few cell values
            try
            {
                if (!File.Exists(outputPath))
                {
                    throw new FileNotFoundException("The generated workbook file was not found.", outputPath);
                }

                Workbook verificationWb = new Workbook(outputPath);
                Worksheet ws = verificationWb.Worksheets[0];
                Console.WriteLine("Verification sample values:");
                Console.WriteLine($"A1 (merged title): {ws.Cells["A1"].StringValue}");
                Console.WriteLine($"B2: {ws.Cells["B2"].StringValue}");
                Console.WriteLine($"E10000: {ws.Cells[9999, 4].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Verification failed:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}