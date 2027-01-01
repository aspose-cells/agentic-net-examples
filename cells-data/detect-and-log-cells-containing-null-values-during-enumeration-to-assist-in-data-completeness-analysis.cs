// Title: Detect and Log Null (Empty) Cells in an Excel Worksheet with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells iterate worksheet and find cells with no value | log empty cells to a text file using Aspose.Cells in .NET | detect null cells in Excel using MaxDataRow and MaxDataColumn Aspose.Cells | Aspose.Cells check for cells without value or formula in C# | create sample workbook when input file is missing with Aspose.Cells
// Tags: null cell detection Aspose.Cells | cell enumeration Aspose.Cells C# | empty Excel cell logging Aspose.Cells | maxdatarow maxdatacolumn bounds Aspose.Cells | sample workbook generation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace NullCellDetector
{
    // The example loads an Excel file (or creates a sample workbook if the file is absent), uses MaxDataRow and MaxDataColumn to determine the data range, iterates through each cell, identifies cells that have neither a value nor a formula (null cells), logs their addresses and coordinates to a text file, reports the total count, and includes error handling for loading and per‑cell processing.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input Excel file path.
            string inputFilePath = args.Length > 0 ? args[0] : "input.xlsx";
            string logFilePath = "null_cells_log.txt";

            try
            {
                // Ensure the input file exists. If not, create a sample workbook.
                if (!File.Exists(inputFilePath))
                {
                    Console.WriteLine($"Input file \"{inputFilePath}\" not found. Creating a sample workbook.");
                    CreateSampleWorkbook(inputFilePath);
                }

                // Load the workbook inside a safe block.
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputFilePath);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Failed to load workbook: {loadEx.Message}");
                    return;
                }

                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Prepare the log file.
                using (StreamWriter logWriter = new StreamWriter(logFilePath, false))
                {
                    logWriter.WriteLine($"Null Cell Detection Log - {DateTime.Now}");
                    logWriter.WriteLine($"Workbook: {Path.GetFullPath(inputFilePath)}");
                    logWriter.WriteLine($"Worksheet: {worksheet.Name}");
                    logWriter.WriteLine(new string('-', 60));

                    // Determine the range that actually contains data.
                    int maxDataRow = cells.MaxDataRow;       // Returns -1 if no data.
                    int maxDataColumn = cells.MaxDataColumn; // Returns -1 if no data.

                    if (maxDataRow == -1 || maxDataColumn == -1)
                    {
                        string msg = "The worksheet contains no data.";
                        Console.WriteLine(msg);
                        logWriter.WriteLine(msg);
                    }
                    else
                    {
                        int nullCellCount = 0;

                        // Enumerate all cells within the data bounds.
                        for (int row = 0; row <= maxDataRow; row++)
                        {
                            for (int col = 0; col <= maxDataColumn; col++)
                            {
                                try
                                {
                                    Cell cell = cells[row, col];

                                    // A cell is considered "null" if it has no value and no formula.
                                    bool isNull = cell.Value == null && string.IsNullOrEmpty(cell.Formula);

                                    if (isNull)
                                    {
                                        nullCellCount++;
                                        string address = cell.Name; // e.g., "A1"
                                        string logEntry = $"Null cell detected at {address} (Row {row + 1}, Column {col + 1})";
                                        Console.WriteLine(logEntry);
                                        logWriter.WriteLine(logEntry);
                                    }
                                }
                                catch (Exception innerEx)
                                {
                                    // Log any unexpected errors while processing a specific cell.
                                    string err = $"Error processing cell at row {row + 1}, column {col + 1}: {innerEx.Message}";
                                    Console.WriteLine(err);
                                    logWriter.WriteLine(err);
                                }
                            }
                        }

                        string summary = $"Detection complete. Total null cells found: {nullCellCount}.";
                        Console.WriteLine(summary);
                        logWriter.WriteLine(new string('-', 60));
                        logWriter.WriteLine(summary);
                    }
                }

                Console.WriteLine($"Log written to \"{Path.GetFullPath(logFilePath)}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception should be reported both to console and log.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
                try
                {
                    File.AppendAllText(logFilePath, $"Error: {ex.Message}{Environment.NewLine}{ex.StackTrace}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any secondary errors while writing the log.
                }
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Populate some cells with data.
            c["A1"].PutValue("ID");
            c["B1"].PutValue("Name");
            c["C1"].PutValue("Score");

            c["A2"].PutValue(1);
            c["B2"].PutValue("Alice");
            // C2 left empty (null)

            c["A3"].PutValue(2);
            // B3 left empty (null)
            c["C3"].PutValue(85);

            c["A4"].PutValue(3);
            c["B4"].PutValue("Charlie");
            c["C4"].PutValue(92);

            // Save the workbook.
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
