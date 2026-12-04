// Title: Split an Excel workbook into column‑grouped CSV files using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# split worksheet columns into separate CSV files | export specific column ranges from Excel to CSV with Aspose.Cells .NET | create multiple CSV files from one workbook by column groups using Aspose | command line tool to convert Excel to CSV and divide columns in C# | save Excel worksheet slices as CSV with configurable column batch size Aspose
// Tags: Aspose.Cells export worksheet columns to CSV | C# batch column export to CSV | Excel column range slicing CSV Aspose | column‑grouped CSV generation .NET | workbook to CSV conversion with column splitting

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookCsvSplitter
{
    // The sample loads an Excel workbook, saves the full first worksheet as a CSV file, then iterates through each worksheet and divides its columns into configurable groups (default size 5). For each column slice a new workbook is created, cell values (including evaluated formulas) are copied, and the slice is saved as a separate CSV file named with the column range. Input file path, column group size, and output folder are supplied via command‑line arguments with validation and defaults.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: WorkbookCsvSplitter <inputExcelPath> [columnGroupSize] [outputFolder]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file does not exist: {inputPath}");
                    return;
                }

                int columnGroupSize = 5; // default
                if (args.Length >= 2 && int.TryParse(args[1], out int parsedSize) && parsedSize > 0)
                {
                    columnGroupSize = parsedSize;
                }

                string outputFolder = Path.GetDirectoryName(Path.GetFullPath(inputPath));
                if (args.Length >= 3 && Directory.Exists(args[2]))
                {
                    outputFolder = args[2];
                }

                // Ensure output folder exists
                Directory.CreateDirectory(outputFolder);

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");
                Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");

                // Convert the entire workbook (first worksheet) to a single CSV file
                string wholeCsvPath = Path.Combine(outputFolder, Path.GetFileNameWithoutExtension(inputPath) + "_full.csv");
                workbook.Save(wholeCsvPath, SaveFormat.Csv);
                Console.WriteLine($"Saved full workbook CSV to: {wholeCsvPath}");

                // Process each worksheet individually and split by column groups
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    string sheetName = sheet.Name;
                    int totalColumns = sheet.Cells.MaxColumn + 1; // MaxColumn is zero‑based
                    int totalRows = sheet.Cells.MaxRow + 1;       // MaxRow is zero‑based

                    if (totalColumns == 0 || totalRows == 0)
                    {
                        Console.WriteLine($"Skipping empty worksheet: {sheetName}");
                        continue;
                    }

                    Console.WriteLine($"Processing worksheet \"{sheetName}\" with {totalRows} rows and {totalColumns} columns.");

                    for (int startCol = 0; startCol < totalColumns; startCol += columnGroupSize)
                    {
                        int endCol = Math.Min(startCol + columnGroupSize - 1, totalColumns - 1);
                        int colCountInGroup = endCol - startCol + 1;

                        // Create a new workbook for this column slice
                        Workbook sliceWorkbook = new Workbook();
                        // Remove any default sheets except the first one
                        while (sliceWorkbook.Worksheets.Count > 1)
                        {
                            sliceWorkbook.Worksheets.RemoveAt(1);
                        }
                        Worksheet sliceSheet = sliceWorkbook.Worksheets[0];
                        sliceSheet.Name = sheetName;

                        // Copy cell values (values only, suitable for CSV)
                        for (int row = 0; row < totalRows; row++)
                        {
                            for (int col = startCol; col <= endCol; col++)
                            {
                                Cell sourceCell = sheet.Cells[row, col];
                                // Destination column index is offset to start at 0
                                Cell destCell = sliceSheet.Cells[row, col - startCol];

                                // Preserve the displayed value (including formulas evaluated)
                                if (sourceCell.Type != CellValueType.IsNull)
                                {
                                    // Use the cell's value; Aspose.Cells will evaluate formulas automatically on Save
                                    destCell.PutValue(sourceCell.Value);
                                }
                            }
                        }

                        // Build output file name
                        string outFileName = $"{sheetName}_cols_{startCol + 1}_to_{endCol + 1}.csv";
                        string outPath = Path.Combine(outputFolder, outFileName);

                        // Save as CSV using default comma separator
                        sliceWorkbook.Save(outPath, SaveFormat.Csv);
                        Console.WriteLine($"Saved column slice CSV: {outPath}");
                    }
                }

                Console.WriteLine("Processing completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
