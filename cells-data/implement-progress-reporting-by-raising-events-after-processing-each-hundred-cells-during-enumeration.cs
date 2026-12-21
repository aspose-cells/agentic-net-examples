// Title: Report cell enumeration progress every 100 cells with custom events in Aspose.Cells for .NET
// Common Searches: how to track progress while iterating over worksheet cells using Aspose.Cells C# | Aspose.Cells raise event after processing each hundred cells in a workbook | C# example of cell enumeration with progress callback in Aspose.Cells | implement progress reporting for large Excel files using Aspose.Cells events | monitor cell processing count during Aspose.Cells worksheet traversal
// Tags: cell enumeration progress events Aspose.Cells | custom EventArgs for Aspose.Cells cell processing | progress callback during worksheet traversal .NET | raise event after every 100 cells C# | Aspose.Cells progress reporting while iterating cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsProgressDemo
{
    // Custom EventArgs to convey progress information
    // Demonstrates how to create a custom EventArgs class and a CellEnumerator that raises a ProgressChanged event after every 100 cells processed while iterating over all used cells in a worksheet. The sample loads or creates a workbook, subscribes to the progress event, and writes the processed cell count to the console, ensuring a final event is emitted for any remaining cells.
    public class CellProcessedEventArgs : EventArgs
    {
        public int CellsProcessed { get; }

        public CellProcessedEventArgs(int cellsProcessed)
        {
            CellsProcessed = cellsProcessed;
        }
    }

    // Class responsible for enumerating cells and raising progress events
    public class CellEnumerator
    {
        // Event raised after each 100 cells are processed
        public event EventHandler<CellProcessedEventArgs> ProgressChanged;

        // Enumerates all used cells in the provided worksheet
        public void Enumerate(Worksheet sheet)
        {
            if (sheet == null) throw new ArgumentNullException(nameof(sheet));

            int processedCount = 0;
            int maxRow = sheet.Cells.MaxDataRow;
            int maxCol = sheet.Cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    // Simulate some processing – here we just read the value
                    var value = cell.Value;

                    processedCount++;

                    // Raise event after each hundred cells
                    if (processedCount % 100 == 0)
                    {
                        OnProgressChanged(processedCount);
                    }
                }
            }

            // If total cells is not a multiple of 100, raise a final event
            if (processedCount % 100 != 0)
            {
                OnProgressChanged(processedCount);
            }
        }

        protected virtual void OnProgressChanged(int processedCount)
        {
            ProgressChanged?.Invoke(this, new CellProcessedEventArgs(processedCount));
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";

            try
            {
                // Ensure the input workbook exists; if not, create a sample workbook
                Workbook workbook;
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"File \"{inputFile}\" not found. Creating a sample workbook with data.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputFile, SaveFormat.Xlsx);
                }

                Worksheet sheet = workbook.Worksheets[0];

                var enumerator = new CellEnumerator();
                enumerator.ProgressChanged += Enumerator_ProgressChanged;

                Console.WriteLine("Starting cell enumeration...");
                enumerator.Enumerate(sheet);
                Console.WriteLine("Cell enumeration completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Event handler that reports progress to the console
        private static void Enumerator_ProgressChanged(object sender, CellProcessedEventArgs e)
        {
            Console.WriteLine($"Processed {e.CellsProcessed} cells...");
        }

        // Helper method to create a workbook with enough data for demonstration
        private static Workbook CreateSampleWorkbook()
        {
            var wb = new Workbook();
            var ws = wb.Worksheets[0];

            // Populate 2000 rows and 10 columns with sample data
            for (int row = 0; row < 2000; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            return wb;
        }
    }
}
