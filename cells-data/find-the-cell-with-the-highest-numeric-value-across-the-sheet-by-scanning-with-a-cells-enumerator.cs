using System;
using Aspose.Cells;

namespace FindMaxNumericCell
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            // If a path is supplied as a command‑line argument, use it; otherwise use a default name.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // For this example we work with the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Variables to keep track of the maximum numeric value and its address.
                double maxValue = double.MinValue;
                string maxCellAddress = null;

                // Use the Cells enumerator to scan every cell in the worksheet.
                // The enumerator yields Cell objects.
                foreach (Cell cell in cells)
                {
                    // Only consider cells that contain a numeric value.
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        double currentValue = cell.DoubleValue;
                        if (currentValue > maxValue)
                        {
                            maxValue = currentValue;
                            maxCellAddress = cell.Name; // e.g., "B5"
                        }
                    }
                }

                if (maxCellAddress != null)
                {
                    Console.WriteLine($"Highest numeric value: {maxValue} found in cell {maxCellAddress}.");

                    // Optional: highlight the cell with a yellow background to visualize the result.
                    Style highlightStyle = workbook.CreateStyle();
                    highlightStyle.ForegroundColor = System.Drawing.Color.Yellow;
                    highlightStyle.Pattern = BackgroundType.Solid;
                    StyleFlag flag = new StyleFlag { CellShading = true };
                    cells[maxCellAddress].SetStyle(highlightStyle, flag);

                    // Save the workbook with the highlight.
                    string outputPath = "output_with_max_highlight.xlsx";
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved with highlighted cell as \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("No numeric cells were found in the worksheet.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}