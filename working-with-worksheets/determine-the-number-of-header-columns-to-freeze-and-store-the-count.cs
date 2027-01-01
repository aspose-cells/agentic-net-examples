using System;
using System.IO;
using Aspose.Cells;

namespace FreezeHeaderColumnsDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Determines how many columns in the first row contain data (treated as header columns),
        /// freezes those columns, stores the count, and saves the workbook.
        /// </summary>
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output_frozen.xlsx";

            try
            {
                // Ensure a workbook exists. If not, create a sample one.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                // Work with the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the number of header columns.
                // Header columns are defined as consecutive non‑empty cells starting from A1 in the first row (row index 0).
                int headerColumnsCount = 0;
                int maxColumnsToCheck = cells.MaxColumn + 1; // Ensure we don't exceed the actual used range.

                for (int col = 0; col < maxColumnsToCheck; col++)
                {
                    // Get the cell in the first row.
                    Cell cell = cells[0, col];
                    // Treat a cell as a header if it contains any value.
                    if (cell.Value != null)
                    {
                        headerColumnsCount++;
                    }
                    else
                    {
                        // Stop counting at the first empty cell (assumes contiguous header block).
                        break;
                    }
                }

                Console.WriteLine($"Detected header columns to freeze: {headerColumnsCount}");

                // Freeze the detected header columns.
                // FreezePanes(row, column, freezedRows, freezedColumns)
                // We want to freeze the top rows (0) and the left columns (headerColumnsCount).
                // The frozen area starts at cell (0, headerColumnsCount) – i.e., the first non‑header column.
                // If headerColumnsCount is 0, we skip freezing.
                if (headerColumnsCount > 0)
                {
                    // Freeze the top pane (row 0) and the left pane (headerColumnsCount columns).
                    // The first two parameters specify the cell where the split occurs.
                    // The last two parameters specify how many rows/columns are frozen.
                    worksheet.FreezePanes(0, headerColumnsCount, 0, headerColumnsCount);
                    Console.WriteLine("Freeze panes applied.");
                }
                else
                {
                    Console.WriteLine("No header columns found; freeze panes not applied.");
                }

                // Store the count somewhere if needed – for demonstration we write it into a hidden cell.
                // Example: write the count into cell Z1 (column index 25) as metadata.
                const int metaColumnIndex = 25; // Column Z (0‑based)
                cells[0, metaColumnIndex].PutValue(headerColumnsCount);
                cells[0, metaColumnIndex].SetStyle(CreateHiddenStyle(workbook));

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with frozen header columns at '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple sample workbook with a few header columns and some data.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample header row (A1 to D1)
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Category");
                cells["D1"].PutValue("Price");

                // Sample data rows
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue("Fruit");
                cells["D2"].PutValue(0.5);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Carrot");
                cells["C3"].PutValue("Vegetable");
                cells["D3"].PutValue(0.3);

                // Save the sample workbook.
                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create sample workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a style that hides the cell (no borders, white font, etc.).
        /// Used to store metadata without affecting visible content.
        /// </summary>
        private static Style CreateHiddenStyle(Workbook workbook)
        {
            Style style = workbook.CreateStyle();
            style.Font.Color = System.Drawing.Color.White;
            style.Font.Size = 1;
            style.IsLocked = false;
            // Aspose.Cells Style does not have an IsHidden property; the visual hiding is achieved via font color/size.
            return style;
        }
    }
}