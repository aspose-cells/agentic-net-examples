// Title: Delete blank rows on the first worksheet using Aspose.Cells for .NET with default DeleteOptions (UpdateReference false)
// Common Searches: aspnet delete empty rows in first worksheet using Aspose.Cells DeleteRows | c# remove blank rows from Excel sheet without updating formulas Aspose.Cells | how to use DeleteOptions default settings to delete rows in Aspose.Cells | iterate MaxDataRow to clean up blank rows in an Excel workbook with Aspose.Cells | sample code for deleting rows based on null cell values in Aspose.Cells C#
// Tags: Aspose.Cells DeleteRows API | DeleteRows with DeleteOptions default | blank row removal Aspose.Cells C# | Excel worksheet cleanup using MaxDataRow | UpdateReference false DeleteOptions example

using System;
using System.IO;
using Aspose.Cells;

namespace DeleteBlankRowsDemo
{
    // The example loads an Excel workbook, scans the first worksheet from the last used row upward, detects rows where every cell is null, deletes those rows with Cells.DeleteRows using a DeleteOptions instance that leaves UpdateReference disabled, and saves the cleaned file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure the input file exists; if not, create a simple workbook for demonstration
            if (!File.Exists(inputPath))
            {
                try
                {
                    var wb = new Workbook();
                    var ws = wb.Worksheets[0];
                    ws.Cells["A1"].PutValue("Header");
                    ws.Cells["A2"].PutValue("Data");
                    ws.Cells["A4"].PutValue("More Data"); // Row 3 will be blank
                    wb.Save(inputPath);
                    Console.WriteLine($"Sample input file created at \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample input file: {ex.Message}");
                    return;
                }
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Prepare DeleteOptions with default settings (UpdateReference = false)
            DeleteOptions deleteOptions = new DeleteOptions
            {
                UpdateReference = false // explicit for clarity
            };

            // Determine the last row that may contain data (zero‑based index)
            int lastDataRow = cells.MaxDataRow;

            // Iterate from bottom to top and delete rows that are completely empty
            for (int row = lastDataRow; row >= 0; row--)
            {
                bool isBlank = true;
                // Use MaxDataColumn to limit scanning to the used column range
                int maxCol = cells.MaxDataColumn;
                for (int col = 0; col <= maxCol; col++)
                {
                    // A cell is considered empty when its type is Null
                    if (cells[row, col].Type != CellValueType.IsNull)
                    {
                        isBlank = false;
                        break;
                    }
                }

                if (isBlank)
                {
                    try
                    {
                        // Delete the blank row using the prepared DeleteOptions
                        cells.DeleteRows(row, 1, deleteOptions);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error deleting row {row}: {ex.Message}");
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Blank rows removed. Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
            }
        }
    }
}
