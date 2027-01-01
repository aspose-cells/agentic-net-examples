// Title: Export Excel workbook rows to CSV using Aspose.Cells LightCellsDataProvider in C#
// Common Searches: asp.net core export large Excel worksheet to CSV using LightCellsDataProvider | c# stream each Excel row to a CSV file with Aspose.Cells LightCells mode | how to write Excel rows to CSV on the fly without loading the whole sheet in memory Aspose.Cells | custom LightCellsDataProvider example for CSV generation in C# | save workbook as CSV using TxtSaveOptions and LightCells in Aspose.Cells
// Tags: LightCellsDataProvider CSV export | TxtSaveOptions LightCells mode | streaming Excel rows to CSV .NET | UTF-8 encoding for CSV Aspose.Cells | row-by-row CSV generation C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace LightCellsCsvExport
{
    // Custom LightCellsDataProvider that writes each processed row to a CSV file.
    // The example defines a CsvLightCellsDataProvider that builds each row as a CSV line, handling quoting, delimiters, and UTF‑8 encoding, then writes it to a StreamWriter. The provider is assigned to TxtSaveOptions with LightCells mode, the workbook is loaded and saved to a dummy MemoryStream, and finally the provider is closed to flush the last row, producing an output.csv file.
    public class CsvLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly StreamWriter _writer;
        private readonly StringBuilder _currentRow = new StringBuilder();
        private bool _firstRow = true;

        public CsvLightCellsDataProvider(string outputCsvPath)
        {
            // Create the writer with UTF-8 encoding (without BOM) for CSV output.
            _writer = new StreamWriter(outputCsvPath, false, new UTF8Encoding(false));
        }

        // Indicates that string values should be gathered (instead of raw values).
        public bool IsGatherString()
        {
            return true;
        }

        // Process all rows.
        public int NextRow()
        {
            return 1; // 1 = continue processing rows, -1 = stop.
        }

        // Process all cells in each row.
        public int NextCell()
        {
            return 1; // 1 = continue processing cells, -1 = stop.
        }

        // Called when a sheet starts processing. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Process only the first worksheet (index 0). Adjust as needed.
            return sheetIndex == 0;
        }

        // Called at the beginning of each row.
        public void StartRow(Row row)
        {
            // If this is not the very first row, flush the previously built CSV line.
            if (!_firstRow)
            {
                _writer.WriteLine(_currentRow.ToString());
                _currentRow.Clear();
            }
            else
            {
                _firstRow = false;
            }
        }

        // Called for each cell that is being processed.
        public void StartCell(Cell cell)
        {
            // Retrieve the cell's string representation.
            string value = cell.StringValue ?? string.Empty;

            // Escape double quotes by doubling them.
            if (value.Contains("\""))
                value = value.Replace("\"", "\"\"");

            // If the value contains commas, quotes, or newlines, wrap it in double quotes.
            if (value.Contains(",") || value.Contains("\n") || value.Contains("\r"))
                value = $"\"{value}\"";

            // Append a comma delimiter if this is not the first cell in the row.
            if (_currentRow.Length > 0)
                _currentRow.Append(',');

            _currentRow.Append(value);
        }

        // Call this method after the LightCells processing is finished to flush the last row.
        public void Close()
        {
            if (_currentRow.Length > 0)
            {
                _writer.WriteLine(_currentRow.ToString());
                _currentRow.Clear();
            }

            _writer.Flush();
            _writer.Dispose();
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output CSV.
            string inputWorkbookPath = "input.xlsx";
            string outputCsvPath = "output.csv";

            // Validate input file existence.
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook '{inputWorkbookPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Configure TxtSaveOptions to use LightCells mode.
                TxtSaveOptions txtOptions = new TxtSaveOptions
                {
                    // Ensure UTF-8 encoding for proper CSV handling.
                    Encoding = Encoding.UTF8,
                    // Assign our custom LightCells data provider.
                    LightCellsDataProvider = new CsvLightCellsDataProvider(outputCsvPath)
                };

                // Save the workbook using the TxtSaveOptions.
                // The actual CSV content is generated by our provider, so the target path is irrelevant.
                // We use a MemoryStream to avoid creating an intermediate file.
                using (MemoryStream dummyStream = new MemoryStream())
                {
                    workbook.Save(dummyStream, txtOptions);
                }

                // After saving, close the provider to flush any remaining data.
                if (txtOptions.LightCellsDataProvider is CsvLightCellsDataProvider csvProvider)
                {
                    csvProvider.Close();
                }

                Console.WriteLine($"CSV export completed successfully. File saved at: {outputCsvPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during CSV export: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
