using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextBoxPositions
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument: the path to an existing Excel file.
        /// The program loads the workbook, iterates through all TextBox controls
        /// on the first worksheet, and writes their positional information to the console.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: AsposeCellsTextBoxPositions <path-to-excel-file>");
                return;
            }

            string workbookPath = args[0];

            // Ensure the file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(workbookPath);

                // Use the first worksheet (index 0). Adjust if needed.
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the collection of TextBox objects
                TextBoxCollection textBoxes = worksheet.TextBoxes;

                int count = textBoxes.Count;
                Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains {count} TextBox(es).");

                // Iterate through each TextBox and output its position and size
                for (int i = 0; i < count; i++)
                {
                    TextBox tb = textBoxes[i];

                    // Position properties (zero‑based row/column indices)
                    int upperLeftRow = tb.UpperLeftRow;
                    int upperLeftColumn = tb.UpperLeftColumn;

                    // Size properties (in pixels)
                    int height = tb.Height;
                    int width = tb.Width;

                    // Placement type (how the shape moves/resizes with cells)
                    PlacementType placement = tb.Placement;

                    Console.WriteLine($"TextBox #{i + 1}:");
                    Console.WriteLine($"  Text                : \"{tb.Text}\"");
                    Console.WriteLine($"  UpperLeftRow        : {upperLeftRow}");
                    Console.WriteLine($"  UpperLeftColumn     : {upperLeftColumn}");
                    Console.WriteLine($"  Width (px)          : {width}");
                    Console.WriteLine($"  Height (px)         : {height}");
                    Console.WriteLine($"  Placement           : {placement}");
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                // Report any exception to the console – no failures are hidden.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}