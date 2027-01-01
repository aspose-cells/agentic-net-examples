// Title: Automatically create additional worksheets when row limit is exceeded using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add new worksheet after 50000 rows | how to split Excel data into multiple sheets with Aspose.Cells .NET | C# overflow handling for large Excel export using Aspose.Cells | write header row on each new sheet Aspose.Cells C# example | dynamic worksheet creation based on row count Aspose.Cells
// Tags: excel row overflow handling Aspose.Cells | dynamic worksheet creation C# | split large dataset across multiple sheets Aspose.Cells | header row replication on new worksheets Aspose.Cells | row limit management Excel workbook .NET

using System;
using System.IO;
using Aspose.Cells;

namespace OverflowDemo
{
    // The sample creates a workbook, writes a header row, and populates 120,000 rows while limiting each worksheet to 50,000 rows. When the limit is reached, a new worksheet is added, the header is copied, and data continues, resulting in multiple sheets saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook
                string outputPath = "OverflowDemo.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? string.Empty;
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Configuration for manual overflow handling
                const int maxRowsPerSheet = 50000;   // rows before creating a new sheet
                const int totalRows = 120000;        // total rows to write
                const int totalColumns = 5;          // number of columns

                // Ensure the first worksheet exists and set its name
                Worksheet primarySheet = workbook.Worksheets[0];
                primarySheet.Name = "Data_1";

                // Write header row to the first sheet
                Cells headerCells = primarySheet.Cells;
                for (int col = 0; col < totalColumns; col++)
                {
                    headerCells[0, col].PutValue($"Header_{col + 1}");
                }

                // Fill data rows, creating new worksheets when the row limit is exceeded
                for (int row = 1; row <= totalRows; row++)
                {
                    // Determine which worksheet this row belongs to
                    int sheetIndex = (row - 1) / maxRowsPerSheet;               // zero‑based index
                    int rowInSheet = (row - 1) % maxRowsPerSheet + 1;           // +1 to keep header row

                    // Add new worksheet if necessary
                    if (sheetIndex >= workbook.Worksheets.Count)
                    {
                        // Add returns the index of the new sheet; retrieve the sheet afterwards
                        int newSheetIdx = workbook.Worksheets.Add();
                        Worksheet newSheet = workbook.Worksheets[newSheetIdx];
                        newSheet.Name = $"Data_{sheetIndex + 1}";

                        // Write header row for the new sheet
                        Cells newHeader = newSheet.Cells;
                        for (int col = 0; col < totalColumns; col++)
                        {
                            newHeader[0, col].PutValue($"Header_{col + 1}");
                        }
                    }

                    // Get the target worksheet and write data
                    Worksheet targetSheet = workbook.Worksheets[sheetIndex];
                    Cells cells = targetSheet.Cells;

                    for (int col = 0; col < totalColumns; col++)
                    {
                        cells[rowInSheet, col].PutValue($"R{row}_C{col + 1}");
                    }
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                // Display information about the generated worksheets
                Console.WriteLine($"Total worksheets created: {workbook.Worksheets.Count}");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    int usedRows = ws.Cells.MaxDataRow + 1; // +1 because rows are zero‑based
                    Console.WriteLine($"Worksheet \"{ws.Name}\": {usedRows} rows used.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
