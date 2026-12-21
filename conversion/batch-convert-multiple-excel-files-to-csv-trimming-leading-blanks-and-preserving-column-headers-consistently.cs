// Title: Batch convert Excel files to UTF-8 CSV while removing leading blank rows and columns using Aspose.Cells for .NET
// Common Searches: C# program to convert all Excel files in a folder to CSV with Aspose.Cells | How to skip leading empty rows and columns when exporting Excel to CSV in .NET | Batch export of .xls, .xlsx, .xlsm files to UTF-8 CSV using Aspose.Cells | Trim blank rows and columns during CSV export with Aspose.Cells in C# | Save first worksheet of multiple workbooks as CSV preserving headers Aspose.Cells
// Tags: Aspose.Cells bulk workbook CSV export | remove leading blanks Aspose.Cells CSV | TxtSaveOptions configuration for CSV Aspose.Cells | export defined cell area to CSV C# | enumerate Excel files in directory using Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace BatchExcelToCsv
{
    // The C# utility scans a given input folder for supported Excel formats (.xls, .xlsx, .xlsm, .xlsb, .ods), loads each workbook with Aspose.Cells, detects the first non‑empty row and column to define an export area, and saves the active worksheet as a UTF‑8 encoded CSV using a comma separator. Leading blank rows and columns are trimmed, column headers are retained, and empty sheets produce empty CSV files. Processed files are written to a configurable output directory with console logging for progress and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are provided, use them; otherwise use default folders relative to the executable.
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            Directory.CreateDirectory(outputFolder);

            // Supported Excel extensions.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods" };
            string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // Skip unsupported files.

                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Determine the first non‑empty row.
                    int firstDataRow = FindFirstNonEmptyRow(cells);
                    // Determine the first non‑empty column.
                    int firstDataColumn = FindFirstNonEmptyColumn(cells);

                    // If the sheet is completely empty, just create an empty CSV.
                    if (firstDataRow == -1 || firstDataColumn == -1)
                    {
                        Console.WriteLine("  Sheet is empty. Creating an empty CSV.");
                        string emptyCsvPath = Path.Combine(outputFolder, Path.GetFileNameWithoutExtension(filePath) + ".csv");
                        File.WriteAllText(emptyCsvPath, string.Empty, Encoding.UTF8);
                        processedCount++;
                        continue;
                    }

                    // Define the export area to exclude leading blank rows/columns.
                    CellArea exportArea = new CellArea
                    {
                        StartRow = firstDataRow,
                        EndRow = cells.MaxDataRow,
                        StartColumn = firstDataColumn,
                        EndColumn = cells.MaxDataColumn
                    };

                    // Configure CSV save options.
                    TxtSaveOptions saveOptions = new TxtSaveOptions
                    {
                        Separator = ',',                     // Use comma as delimiter.
                        Encoding = Encoding.UTF8,            // UTF‑8 encoding.
                        ExportAllSheets = false,             // Export only the active sheet.
                        ExportArea = exportArea,             // Trim leading blanks.
                        // The following property exists in recent versions; if not, it will be ignored at compile time.
                        // TrimLeadingBlankRowAndColumn = true
                    };

                    // Build output file path.
                    string outputFile = Path.Combine(outputFolder, Path.GetFileNameWithoutExtension(filePath) + ".csv");

                    // Save as CSV.
                    workbook.Save(outputFile, saveOptions);

                    Console.WriteLine($"  Saved CSV to: {outputFile}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine($"Batch conversion completed. {processedCount} file(s) processed.");
        }

        private static int FindFirstNonEmptyRow(Cells cells)
        {
            for (int row = 0; row <= cells.MaxDataRow; row++)
            {
                for (int col = 0; col <= cells.MaxDataColumn; col++)
                {
                    if (!IsCellEmpty(cells[row, col]))
                        return row;
                }
            }
            return -1;
        }

        /// <summary>
        /// Finds the index of the first column that contains at least one non‑empty cell.
        /// Returns -1 if all columns are empty.
        /// </summary>
        private static int FindFirstNonEmptyColumn(Cells cells)
        {
            for (int col = 0; col <= cells.MaxDataColumn; col++)
            {
                for (int row = 0; row <= cells.MaxDataRow; row++)
                {
                    if (!IsCellEmpty(cells[row, col]))
                        return col;
                }
            }
            return -1;
        }

        /// <summary>
        /// Determines whether a cell is considered empty (null, empty string, or whitespace only).
        /// </summary>
        private static bool IsCellEmpty(Cell cell)
        {
            if (cell == null)
                return true;

            // Check for null value.
            if (cell.Value == null)
                return true;

            // For string values, treat whitespace-only as empty.
            if (cell.Type == CellValueType.IsString)
            {
                string str = cell.StringValue;
                return string.IsNullOrWhiteSpace(str);
            }

            // For other types (numeric, date, boolean, etc.) consider them non‑empty.
            return false;
        }
    }
}
