using System;
using System.IO;
using Aspose.Cells;

namespace DisplayRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Ensure a sample workbook exists and fill it with data.
                // -----------------------------------------------------------------
                string workbookPath = "SampleData.xlsx";

                if (!File.Exists(workbookPath))
                {
                    // Create a new workbook and populate a 10x5 block (A1:E10).
                    Workbook wbCreate = new Workbook();
                    Worksheet wsCreate = wbCreate.Worksheets[0];
                    wsCreate.Name = "DataSheet";

                    for (int row = 0; row < 10; row++)
                    {
                        for (int col = 0; col < 5; col++)
                        {
                            wsCreate.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    wbCreate.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook created and saved to '{workbookPath}'.");
                }
                else
                {
                    Console.WriteLine($"Workbook '{workbookPath}' already exists.");
                }

                // -----------------------------------------------------------------
                // 2. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 3. Define the DisplayRange (B3:D7) using CellArea.
                // -----------------------------------------------------------------
                CellArea displayArea = new CellArea
                {
                    StartRow = 2,      // Row index 2 => third row (B3)
                    StartColumn = 1,   // Column index 1 => column B
                    EndRow = 6,        // Row index 6 => seventh row (D7)
                    EndColumn = 3      // Column index 3 => column D
                };

                Console.WriteLine($"DisplayRange set to rows {displayArea.StartRow}-{displayArea.EndRow}, columns {displayArea.StartColumn}-{displayArea.EndColumn}.");

                // -----------------------------------------------------------------
                // 4. Enumerate only the cells that lie within the defined range.
                // -----------------------------------------------------------------
                Console.WriteLine("\nEnumerating cells inside the DisplayRange:");
                for (int r = displayArea.StartRow; r <= displayArea.EndRow; r++)
                {
                    for (int c = displayArea.StartColumn; c <= displayArea.EndColumn; c++)
                    {
                        var cell = worksheet.Cells[r, c];
                        string cellRef = CellsHelper.CellIndexToName(r, c);
                        Console.WriteLine($"{cellRef}: {cell.StringValue}");
                    }
                }

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook after any modifications.
                // -----------------------------------------------------------------
                string outputPath = "ModifiedData.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}