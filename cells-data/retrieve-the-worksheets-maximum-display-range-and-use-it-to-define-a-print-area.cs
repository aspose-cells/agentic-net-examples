using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPrintAreaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Replace with an existing file if desired.
            const string inputPath = "input.xlsx";
            // Path for the output workbook.
            const string outputPath = "output_with_printarea.xlsx";

            Workbook workbook = null;

            // Load an existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                try
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";

                    // Populate a rectangular block of data (A1 to D10).
                    for (int row = 0; row < 10; row++)
                    {
                        for (int col = 0; col < 4; col++)
                        {
                            ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    Console.WriteLine("Created a sample workbook with data in range A1:D10.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // Ensure workbook was successfully created or loaded.
            if (workbook == null)
            {
                Console.WriteLine("Workbook is null. Exiting.");
                return;
            }

            // Obtain the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the maximum display range (Range) of the worksheet.
            Aspose.Cells.Range maxDisplayRange = worksheet.Cells.MaxDisplayRange;

            // Calculate start and end indices.
            int startRow = maxDisplayRange.FirstRow;
            int startColumn = maxDisplayRange.FirstColumn;
            int endRow = startRow + maxDisplayRange.RowCount - 1;
            int endColumn = startColumn + maxDisplayRange.ColumnCount - 1;

            // Convert the indices to A1 style addresses.
            string startAddress = CellsHelper.CellIndexToName(startRow, startColumn);
            string endAddress = CellsHelper.CellIndexToName(endRow, endColumn);

            // Build the print area string in the format "A1:D10".
            string printArea = $"{startAddress}:{endAddress}";

            try
            {
                // Assign the print area to the worksheet's PageSetup.
                worksheet.PageSetup.PrintArea = printArea;
                Console.WriteLine($"Maximum display range detected: {printArea}");
                Console.WriteLine("Print area has been set on the worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set print area: {ex.Message}");
                return;
            }

            // Save the workbook with the new print area.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}