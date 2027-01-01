using System;
using System.IO;
using Aspose.Cells;

namespace RemoveEmptyColumnsAndExportJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
            }
            else
            {
                Console.WriteLine("Please provide the path to the input XLS file as the first argument.");
                return;
            }

            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                // Default output file in the same folder as the input
                outputPath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_cleaned.json");
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            string? outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(inputPath);

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        RemoveEmptyColumns(sheet);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Failed to clean worksheet \"{sheet.Name}\": {ex.Message}");
                    }
                }

                // Save the cleaned workbook as JSON
                workbook.Save(outputPath, SaveFormat.Json);
                Console.WriteLine($"Successfully saved cleaned JSON to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Removes columns that contain only empty cells from the given worksheet.
        /// </summary>
        /// <param name="sheet">The worksheet to clean.</param>
        private static void RemoveEmptyColumns(Worksheet sheet)
        {
            // Determine the used range boundaries
            int maxRow = sheet.Cells.MaxRow;       // zero‑based index of the last used row
            int maxColumn = sheet.Cells.MaxColumn; // zero‑based index of the last used column

            // Iterate from the last column to the first to avoid index shifting when deleting
            for (int col = maxColumn; col >= 0; col--)
            {
                bool columnIsEmpty = true;

                // Scan all rows in this column
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = sheet.Cells[row, col];

                    // A cell is considered non‑empty if its type is not Null
                    if (cell.Type != CellValueType.IsNull)
                    {
                        columnIsEmpty = false;
                        break;
                    }
                }

                // Delete the column if it is empty
                if (columnIsEmpty)
                {
                    sheet.Cells.DeleteColumn(col);
                }
            }
        }
    }
}