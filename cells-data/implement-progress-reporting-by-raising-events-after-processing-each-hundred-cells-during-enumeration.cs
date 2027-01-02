using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsProgressDemo
{
    // Delegate for progress reporting
    public delegate void CellsProcessedEventHandler(object sender, CellsProcessedEventArgs e);

    // Event args containing processed cell count
    public class CellsProcessedEventArgs : EventArgs
    {
        public int CellsProcessed { get; }

        public CellsProcessedEventArgs(int cellsProcessed)
        {
            CellsProcessed = cellsProcessed;
        }
    }

    // Processor that enumerates cells and raises progress events every 100 cells
    public class CellProcessor
    {
        // Event raised after each batch of 100 cells
        public event CellsProcessedEventHandler CellsProcessed;

        // Method to invoke the event safely
        protected virtual void OnCellsProcessed(int count)
        {
            CellsProcessed?.Invoke(this, new CellsProcessedEventArgs(count));
        }

        // Enumerates all cells in the given worksheet
        public void ProcessWorksheet(Worksheet worksheet)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));

            Cells cells = worksheet.Cells;
            int totalCells = cells.Count; // total number of non‑empty cells
            int processed = 0;

            // Iterate through each cell (including empty ones) using the Cells iterator
            // The Cells collection implements IEnumerable<Cell>
            foreach (Cell cell in cells)
            {
                // Example processing: just read the value (could be any operation)
                var value = cell.Value;

                processed++;

                // Raise event after each 100 cells
                if (processed % 100 == 0 || processed == totalCells)
                {
                    OnCellsProcessed(processed);
                }
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to a temporary workbook file (created at runtime)
            const string workbookPath = "DemoWorkbook.xlsx";

            // Create a workbook and fill it with sample data (e.g., 1500 cells)
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells A1 to Z60 (26 * 60 = 1560 cells)
            int rows = 60;
            int cols = 26;
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    string address = CellsHelper.CellIndexToName(r, c);
                    sheet.Cells[address].PutValue($"R{r + 1}C{c + 1}");
                }
            }

            // Save the workbook so that the file exists on disk (optional for demo)
            workbook.Save(workbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook created with {rows * cols} populated cells at '{workbookPath}'.\n");

            // Load the workbook (demonstrates typical usage where the file already exists)
            Workbook loadedWorkbook = new Workbook(workbookPath);
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

            // Instantiate the processor and subscribe to the progress event
            CellProcessor processor = new CellProcessor();
            processor.CellsProcessed += Processor_CellsProcessed;

            Console.WriteLine("Starting cell enumeration with progress reporting every 100 cells...\n");

            // Process the worksheet
            processor.ProcessWorksheet(loadedSheet);

            Console.WriteLine("\nCell enumeration completed.");
        }

        // Event handler that receives progress updates
        private static void Processor_CellsProcessed(object sender, CellsProcessedEventArgs e)
        {
            Console.WriteLine($"Processed {e.CellsProcessed} cells.");
        }
    }
}