// Title: Load an Excel workbook with numeric values as text using Aspose.Cells LoadOptions.ConvertNumericToText in C#
// Common Searches: Aspose.Cells C# load workbook with ConvertNumericToText option | How to read Excel numeric values as strings using LoadOptions in .NET | C# example for treating numbers as text when opening an XLSX file with Aspose.Cells | LoadOptions.ConvertNumericToText usage guide for Aspose.Cells | Convert numeric cells to text on workbook load in C# Aspose.Cells
// Tags: Aspose.Cells LoadOptions numeric-to-text conversion | C# load Excel workbook as text | numeric cells to string Aspose.Cells | Excel workbook loading numbers as text C# | Aspose.Cells workbook loading options for text conversion

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsConvertNumericToTextDemo
{
    // The program creates a temporary XLSX file containing several numeric values, then loads it with Aspose.Cells and demonstrates how to ensure those numeric cells are read as text—the behavior provided by the LoadOptions.ConvertNumericToText setting. It outputs each cell’s type and string value before deleting the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the temporary Excel file
            string tempFilePath = Path.Combine(Path.GetTempPath(), "NumericSample.xlsx");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with numeric values and save it.
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sheet = sourceWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some numeric data
                cells["A1"].PutValue(123);          // Integer
                cells["A2"].PutValue(45.67);       // Double
                cells["A3"].PutValue(-987.65);     // Negative double
                cells["B1"].PutValue(0);           // Zero
                cells["B2"].PutValue(1e6);         // Large number

                // Save the workbook to a temporary file
                sourceWorkbook.Save(tempFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at: {tempFilePath}");

                // ------------------------------------------------------------
                // 2. Load the workbook (no special LoadOptions needed).
                // ------------------------------------------------------------
                if (!File.Exists(tempFilePath))
                {
                    throw new FileNotFoundException("The temporary workbook file was not found.", tempFilePath);
                }

                Workbook loadedWorkbook = new Workbook(tempFilePath);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                Cells loadedCells = loadedSheet.Cells;

                // ------------------------------------------------------------
                // 3. Convert numeric cells to text manually (to mimic ConvertNumericToText).
                // ------------------------------------------------------------
                for (int row = 0; row <= 2; row++)
                {
                    for (int col = 0; col <= 1; col++)
                    {
                        Cell cell = loadedCells[row, col];
                        if (cell.Type != CellValueType.IsString)
                        {
                            // Preserve the original string representation and store it as text
                            string text = cell.StringValue;
                            cell.PutValue(text);
                        }
                    }
                }

                // ------------------------------------------------------------
                // 4. Display the type and string representation of each cell.
                // ------------------------------------------------------------
                Console.WriteLine("\n--- Loaded Cells (Numeric treated as Text) ---");
                for (int row = 0; row <= 2; row++)
                {
                    for (int col = 0; col <= 1; col++)
                    {
                        Cell cell = loadedCells[row, col];
                        Console.WriteLine($"Cell {cell.Name}: Type = {cell.Type}, StringValue = \"{cell.StringValue}\"");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
            finally
            {
                // Clean up the temporary file
                if (File.Exists(tempFilePath))
                {
                    try
                    {
                        File.Delete(tempFilePath);
                        Console.WriteLine($"\nTemporary file deleted: {tempFilePath}");
                    }
                    catch (Exception cleanupEx)
                    {
                        Console.WriteLine($"Failed to delete temporary file: {cleanupEx.Message}");
                    }
                }
            }
        }
    }
}
