using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "SampleWithDuplicates.xlsx";
        const string outputPath = "SampleWithoutDuplicates.xlsx";

        // Ensure the sample workbook exists.
        if (!File.Exists(inputPath))
        {
            CreateSampleWorkbook(inputPath);
            Console.WriteLine($"Sample workbook created at '{inputPath}'.");
        }

        try
        {
            // Load the workbook safely.
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Fixed range for demonstration (A1:A10).
            const string rangeRef = "A1:A10";

            // Create a Range object for the specified address.
            Aspose.Cells.Range range = sheet.Cells.CreateRange(rangeRef);

            // Use default FindOptions (no need to set unavailable properties).
            FindOptions findOptions = new FindOptions();

            // Iterate through each cell in the range and clear duplicates.
            for (int r = range.FirstRow; r < range.FirstRow + range.RowCount; r++)
            {
                for (int c = range.FirstColumn; c < range.FirstColumn + range.ColumnCount; c++)
                {
                    Cell currentCell = sheet.Cells[r, c];
                    object cellValue = currentCell.Value;

                    // Skip empty cells.
                    if (cellValue == null)
                        continue;

                    try
                    {
                        // Find the next occurrence of the same value after the current cell.
                        Cell duplicate = sheet.Cells.Find(cellValue, currentCell, findOptions);

                        // If a duplicate is found and it is a different cell, clear it.
                        if (duplicate != null &&
                            !(duplicate.Row == currentCell.Row && duplicate.Column == currentCell.Column))
                        {
                            duplicate.PutValue(string.Empty);
                            Console.WriteLine($"Duplicate value '{cellValue}' at {duplicate.Name} cleared.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing cell {currentCell.Name}: {ex.Message}");
                    }
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved without duplicates at '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }

    /// <summary>
    /// Creates a sample workbook with duplicate entries in column A.
    /// </summary>
    /// <param name="path">File path to save the workbook.</param>
    private static void CreateSampleWorkbook(string path)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate column A with duplicate values.
            string[] values = { "Apple", "Banana", "Apple", "Cherry", "Banana", "Date", "Apple", "Cherry", "Date", "Fig" };
            for (int i = 0; i < values.Length; i++)
            {
                ws.Cells[i, 0].PutValue(values[i]); // Column A (index 0)
            }

            wb.Save(path);
            Console.WriteLine($"Sample workbook saved at '{path}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
        }
    }
}