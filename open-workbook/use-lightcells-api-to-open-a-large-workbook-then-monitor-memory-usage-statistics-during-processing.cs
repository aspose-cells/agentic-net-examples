// Title: C# example: monitor private memory while saving a large Excel workbook with Aspose.Cells LightCells API
// Common Searches: how to track private memory usage during LightCells save in Aspose.Cells C# | log memory consumption per row when exporting large Excel file using LightCellsDataProvider | Aspose.Cells LightCells memory monitoring example for large workbooks in .NET | measure process memory while copying worksheet data with LightCellsDataProvider | C# code to monitor memory while saving Excel using LightCells mode
// Tags: LightCellsDataProvider memory monitoring | Aspose.Cells large workbook save | C# private memory logging during Excel export | row-wise memory tracking with LightCells | copy worksheet cells using LightCellsDataProvider

using System;
using System.Diagnostics;
using Aspose.Cells;

namespace LightCellsMemoryMonitor
{
    // The sample loads a source workbook, creates an empty target workbook, and saves it with LightCells mode while a custom LightCellsDataProvider logs the process's private memory at start, after each processed row, and at the end, enabling developers to monitor memory consumption when handling large Excel files in C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: LightCellsMemoryMonitor <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Show initial memory usage
            LogMemory("Application start");

            // Load the large workbook normally (this may use memory, but we will later save with LightCells)
            Workbook sourceWorkbook;
            try
            {
                sourceWorkbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Create a new workbook that will receive data via LightCells
            Workbook targetWorkbook = new Workbook();
            Worksheet targetSheet = targetWorkbook.Worksheets[0];

            // Configure LightCells save options with a custom data provider that monitors memory
            XlsSaveOptions saveOptions = new XlsSaveOptions();
            saveOptions.LightCellsDataProvider = new MemoryMonitoringLightCellsDataProvider(
                sourceWorkbook.Worksheets[0],
                targetSheet);

            // Save using LightCells mode
            try
            {
                Console.WriteLine("Saving workbook using LightCells mode...");
                targetWorkbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during LightCells save: {ex.Message}");
                return;
            }

            // Final memory usage
            LogMemory("Application end");
        }

        private static void LogMemory(string context)
        {
            Process proc = Process.GetCurrentProcess();
            long privateBytes = proc.PrivateMemorySize64;
            Console.WriteLine($"{DateTime.Now:HH:mm:ss.fff} [{context}] Private Memory: {privateBytes / (1024 * 1024)} MB");
        }
    }

    public class MemoryMonitoringLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly Worksheet _sourceWorksheet;
        private readonly Worksheet _targetWorksheet;

        public MemoryMonitoringLightCellsDataProvider(Worksheet sourceWorksheet, Worksheet targetWorksheet)
        {
            _sourceWorksheet = sourceWorksheet ?? throw new ArgumentNullException(nameof(sourceWorksheet));
            _targetWorksheet = targetWorksheet ?? throw new ArgumentNullException(nameof(targetWorksheet));
        }

        // Indicates whether string values should be gathered (required for most scenarios)
        public bool IsGatherString()
        {
            return true;
        }

        // Called once for each sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Process only the first sheet (index 0) for this demo.
            return sheetIndex == 0;
        }

        // Called at the beginning of each row.
        public void StartRow(Row row)
        {
            LogMemory($"StartRow {row.Index}");
        }

        // Called for each cell that needs to be processed.
        public void StartCell(Cell cell)
        {
            // Copy the value from the source worksheet to the target cell.
            Cell srcCell = _sourceWorksheet.Cells[cell.Row, cell.Column];
            cell.PutValue(srcCell.Value);
        }

        // Determines the next row to process. Returning -1 lets Aspose.Cells continue sequentially.
        public int NextRow()
        {
            return -1; // Process all rows in order.
        }

        // Determines the next cell to process within the current row. Returning -1 processes all cells.
        public int NextCell()
        {
            return -1; // Process all cells in order.
        }

        private void LogMemory(string context)
        {
            Process proc = Process.GetCurrentProcess();
            long privateBytes = proc.PrivateMemorySize64;
            Console.WriteLine($"{DateTime.Now:HH:mm:ss.fff} [{context}] Private Memory: {privateBytes / (1024 * 1024)} MB");
        }
    }
}
