using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsvWithoutHeaders
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: dotnet run <inputWorkbookPath>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Process each worksheet individually
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    Cells cells = sheet.Cells;

                    // Determine the used range
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If there are no rows, skip this sheet
                    if (maxRow < 0 || maxCol < 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" is empty. Skipping.");
                        continue;
                    }

                    // Assume the first row (row 0) contains column headers.
                    // Start exporting from the second row (row 1) if it exists.
                    int startRow = 1;
                    if (maxRow < startRow)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains only header row. No data to export.");
                        continue;
                    }

                    // Define the export area (excluding header row)
                    CellArea exportArea = new CellArea
                    {
                        StartRow = startRow,
                        EndRow = maxRow,
                        StartColumn = 0,
                        EndColumn = maxCol
                    };

                    // Configure CSV save options
                    TxtSaveOptions saveOptions = new TxtSaveOptions
                    {
                        Separator = ',',                 // Use comma as delimiter
                        ExportAllSheets = false,         // Export only the active sheet
                        ExportArea = exportArea,         // Export only the data area without headers
                        Encoding = System.Text.Encoding.UTF8,
                        KeepSeparatorsForBlankRow = false,
                        TrimLeadingBlankRowAndColumn = true,
                        TrimTailingBlankCells = true
                    };

                    // Build output file name based on worksheet name
                    string safeSheetName = MakeFileSystemSafe(sheet.Name);
                    string outputFileName = $"{Path.GetFileNameWithoutExtension(inputPath)}_{safeSheetName}.csv";
                    string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? "", outputFileName);

                    // Activate the current sheet before saving
                    workbook.Worksheets.ActiveSheetIndex = sheetIndex;

                    // Save as CSV
                    workbook.Save(outputPath, saveOptions);

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" saved to \"{outputPath}\" (data only, headers excluded).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}