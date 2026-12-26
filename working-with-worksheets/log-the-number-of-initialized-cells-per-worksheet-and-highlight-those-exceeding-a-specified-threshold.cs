using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace CellInitializationLogger
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the input Excel file.
        ///   2. Threshold for the number of initialized cells per worksheet (integer).
        /// Example:
        ///   CellInitializationLogger.exe input.xlsx 1000
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: CellInitializationLogger <inputFilePath> <cellCountThreshold>");
                return;
            }

            string inputPath = args[0];
            string thresholdArg = args[1];
            int cellCountThreshold;

            // Verify input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Validate threshold argument
            if (!int.TryParse(thresholdArg, out cellCountThreshold) || cellCountThreshold < 0)
            {
                Console.WriteLine($"Error: Threshold \"{thresholdArg}\" is not a valid non‑negative integer.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{Path.GetFileName(inputPath)}\" successfully.");

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range using MaxDataRow/MaxDataColumn.
                    // These properties return -1 when the sheet is empty.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    int initializedCellCount = 0;

                    if (maxRow >= 0 && maxCol >= 0)
                    {
                        // Iterate through the used range and count non‑empty cells.
                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];
                                // Use Cell.Type to determine emptiness (CellValueType.IsNull means empty)
                                if (cell.Type != CellValueType.IsNull)
                                {
                                    initializedCellCount++;
                                }
                            }
                        }
                    }

                    Console.WriteLine($"Worksheet \"{sheet.Name}\": {initializedCellCount} initialized cells.");

                    // Highlight worksheets that exceed the threshold.
                    if (initializedCellCount > cellCountThreshold)
                    {
                        // Set the worksheet tab color to red.
                        sheet.TabColor = Color.Red;

                        // Apply a light red background to all used cells.
                        Style highlightStyle = workbook.CreateStyle();
                        highlightStyle.ForegroundColor = ColorTranslator.FromHtml("#FFCCCC");
                        highlightStyle.Pattern = BackgroundType.Solid;

                        StyleFlag flag = new StyleFlag();
                        flag.CellShading = true;

                        // Apply the style to the used range.
                        if (maxRow >= 0 && maxCol >= 0)
                        {
                            // Fully qualify Aspose.Cells.Range to avoid conflict with System.Range
                            Aspose.Cells.Range usedRange = cells.CreateRange(0, 0, maxRow + 1, maxCol + 1);
                            usedRange.ApplyStyle(highlightStyle, flag);
                        }

                        Console.WriteLine($"  -> Exceeds threshold ({cellCountThreshold}). Worksheet highlighted.");
                    }
                }

                // Save the modified workbook.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_highlighted.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processed workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}