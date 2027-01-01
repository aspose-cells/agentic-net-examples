using System;
using System.IO;
using Aspose.Cells;

namespace BatchWorkbookConversion
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects two arguments:
        ///   1. Input folder containing Excel workbooks (*.xlsx, *.xls, *.xlsm, etc.)
        ///   2. Output folder where HTML files will be saved.
        /// If arguments are missing, the program uses default folders relative to the executable.
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output directories
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            // Ensure input folder exists
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: \"{inputFolder}\".");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputFolder);

            // Supported Excel extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".csv", ".ods" };

            // Enumerate files
            var files = Directory.GetFiles(inputFolder);
            if (files.Length == 0)
            {
                Console.WriteLine($"No files found in \"{inputFolder}\".");
                return;
            }

            foreach (var filePath in files)
            {
                try
                {
                    if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    {
                        Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(filePath)}");
                        continue;
                    }

                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found: {filePath}");
                        continue;
                    }

                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Load workbook
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        // Determine if any worksheet contains borders
                        bool hasBorders = WorkbookContainsBorders(workbook);

                        // Configure HTML save options
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                        {
                            ExportGridLines = hasBorders,          // Toggle based on border presence
                            ExportActiveWorksheetOnly = false,     // Export whole workbook
                            ExportHiddenWorksheet = true           // Keep default behavior
                        };

                        // Build output file name (same base name, .html extension)
                        string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                        string outputPath = Path.Combine(outputFolder, outputFileName);

                        // Save to HTML
                        workbook.Save(outputPath, htmlOptions);

                        Console.WriteLine($"Saved HTML to \"{outputPath}\". ExportGridLines = {hasBorders}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }

        /// <summary>
        /// Checks whether any cell in any worksheet of the given workbook has a border applied.
        /// </summary>
        /// <param name="workbook">The workbook to inspect.</param>
        /// <returns>True if at least one cell has a border; otherwise false.</returns>
        private static bool WorkbookContainsBorders(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the used range to limit iteration
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                // If the sheet is empty, continue to next sheet
                if (maxRow < 0 || maxCol < 0)
                    continue;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        // Skip empty cells (no style information)
                        if (cell == null)
                            continue;

                        Style style = cell.GetStyle();

                        // Examine all four border types
                        if (HasAnyBorder(style))
                            return true;
                    }
                }
            }

            return false;
        }

        /// <summary>
        /// Determines whether the provided style has any border line style other than None.
        /// </summary>
        /// <param name="style">Cell style to examine.</param>
        /// <returns>True if any border is set; otherwise false.</returns>
        private static bool HasAnyBorder(Style style)
        {
            // BorderType enumeration includes: Top, Bottom, Left, Right, DiagonalDown, DiagonalUp, etc.
            foreach (BorderType borderType in Enum.GetValues(typeof(BorderType)))
            {
                // Some border types (e.g., DiagonalDown) may not be relevant for gridlines,
                // but checking all does not hurt.
                if (style.Borders[borderType].LineStyle != CellBorderType.None)
                    return true;
            }

            return false;
        }
    }
}