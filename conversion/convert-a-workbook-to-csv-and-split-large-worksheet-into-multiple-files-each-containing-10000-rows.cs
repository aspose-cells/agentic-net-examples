// Title: Convert an Excel workbook to CSV and split a large worksheet into 10,000‑row CSV chunks with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# export first worksheet to CSV and split into 10k‑row files | C# code to save an Excel sheet as CSV and create multiple CSV parts of 10000 rows each using Aspose.Cells | How to chunk a large Excel worksheet into separate CSV files with Aspose.Cells .NET | Generate multiple CSV files from one Excel workbook with a row limit using Aspose.Cells | Split Excel data into 10,000‑row CSV chunks programmatically in .NET
// Tags: Aspose.Cells workbook to CSV conversion | CSV chunking with TxtSaveOptions | split worksheet rows into multiple CSV files C# | export active sheet as CSV Aspose.Cells | row‑wise Excel to CSV splitting .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsvAndSplit
{
    // The example loads an Excel workbook, saves the active worksheet as a full CSV file, then iterates through the first sheet copying rows in batches of 10,000 into new workbooks. Each batch is saved as a separate CSV file using TxtSaveOptions with a comma delimiter, producing a set of 10,000‑row CSV chunks in a specified output folder.
    class Program
    {
        // Size of each split file (number of rows)
        private const int ChunkSize = 10000;

        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputWorkbookPath = "input.xlsx";
            string fullCsvPath = "full_output.csv";
            string splitOutputFolder = "splits";

            // Validate input file existence
            if (!File.Exists(inputWorkbookPath))
            {
                Console.Error.WriteLine($"Error: Input workbook \"{inputWorkbookPath}\" does not exist.");
                return;
            }

            // Ensure the splits folder exists
            try
            {
                Directory.CreateDirectory(splitOutputFolder);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error creating output directory \"{splitOutputFolder}\": {ex.Message}");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputWorkbookPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error loading workbook \"{inputWorkbookPath}\": {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 1. Convert the whole workbook (active sheet) to CSV
            // -------------------------------------------------
            TxtSaveOptions csvOptions = new TxtSaveOptions
            {
                Separator = ',',          // Use comma as delimiter
                ExportAllSheets = false   // Export only the active sheet
            };

            try
            {
                workbook.Save(fullCsvPath, csvOptions);
                Console.WriteLine($"Full workbook saved as CSV to \"{fullCsvPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error saving full CSV: {ex.Message}");
                // Continue to splitting even if full export fails
            }

            // -------------------------------------------------
            // 2. Split the first worksheet into chunks of 10,000 rows
            // -------------------------------------------------
            if (workbook.Worksheets.Count == 0)
            {
                Console.Error.WriteLine("The workbook contains no worksheets.");
                return;
            }

            Worksheet sourceSheet = workbook.Worksheets[0];
            int totalRows = sourceSheet.Cells.MaxDataRow + 1; // MaxDataRow is zero‑based
            int totalColumns = sourceSheet.Cells.MaxDataColumn + 1;

            if (totalRows == 0)
            {
                Console.WriteLine("The source worksheet contains no data. No split files will be created.");
                return;
            }

            int chunkIndex = 1;
            for (int startRow = 0; startRow < totalRows; startRow += ChunkSize)
            {
                int rowsInChunk = Math.Min(ChunkSize, totalRows - startRow);

                // Create a new workbook for this chunk
                Workbook chunkWorkbook = new Workbook();
                Worksheet chunkSheet = chunkWorkbook.Worksheets[0];

                // Copy cell values (styles are not required for CSV output)
                for (int r = 0; r < rowsInChunk; r++)
                {
                    for (int c = 0; c < totalColumns; c++)
                    {
                        Cell sourceCell = sourceSheet.Cells[startRow + r, c];
                        if (sourceCell != null && sourceCell.Type != CellValueType.IsNull)
                        {
                            // Preserve the raw value (string, number, date, etc.)
                            chunkSheet.Cells[r, c].PutValue(sourceCell.Value);
                        }
                    }
                }

                // Save the chunk as CSV
                string chunkFileName = Path.Combine(splitOutputFolder, $"chunk_{chunkIndex}.csv");
                try
                {
                    chunkWorkbook.Save(chunkFileName, csvOptions);
                    Console.WriteLine($"Chunk {chunkIndex} saved with {rowsInChunk} rows to \"{chunkFileName}\".");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error saving chunk {chunkIndex}: {ex.Message}");
                    // Continue with next chunk
                }

                chunkIndex++;
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
