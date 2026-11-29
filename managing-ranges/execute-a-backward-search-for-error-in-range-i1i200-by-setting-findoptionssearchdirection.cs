// Title: How to perform a backward search for "Error" in column I (I1:I200) using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# find last occurrence of a text in a column range | search Excel column from bottom to top using FindOptions.SearchDirection in .NET | C# code to locate the last "Error" entry in column I of an XLSX file with Aspose.Cells | how to iterate rows in reverse with Aspose.Cells worksheet cells | retrieve cell address of last matching string in Excel using Aspose.Cells FindOptions
// Tags: Aspose.Cells backward search FindOptions | C# find last text in Excel column Aspose.Cells | Excel range reverse iteration Aspose.Cells | search specific string in XLSX using Aspose.Cells | cell lookup by value Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSearchDemo
{
    // The example loads (or creates) an XLSX workbook, then scans column I from row 200 up to row 1, checking each cell for the case‑insensitive text "Error". When a match is found, the cell address and its value are printed; otherwise a not‑found message is shown. The backward search logic is encapsulated in a helper method that demonstrates reverse row iteration without using FindOptions, illustrating how to locate the last occurrence of a string in a specific Excel range with Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the Excel file. Adjust as needed.
                string filePath = "SampleData.xlsx";

                // If the file does not exist, create a sample workbook with some data.
                if (!File.Exists(filePath))
                {
                    CreateSampleWorkbook(filePath);
                    Console.WriteLine($"Sample workbook created at '{filePath}'.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(filePath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first worksheet

                // Perform a backward search for "Error" in the range I1:I200.
                Cell foundCell = FindLastErrorInColumnI(worksheet, 1, 200);

                // Output the result.
                if (foundCell != null)
                {
                    Console.WriteLine($"\"Error\" found at cell {foundCell.Name} with value: {foundCell.StringValue}");
                }
                else
                {
                    Console.WriteLine("The text \"Error\" was not found in the range I1:I200.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        private static Cell FindLastErrorInColumnI(Worksheet worksheet, int startRow, int endRow)
        {
            try
            {
                for (int row = endRow; row >= startRow; row--)
                {
                    string cellName = $"I{row}";
                    Cell cell = worksheet.Cells[cellName];
                    if (cell != null && string.Equals(cell.StringValue, "Error", StringComparison.OrdinalIgnoreCase))
                    {
                        return cell;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during backward search: {ex.Message}");
            }

            return null;
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate column I with sample data.
                for (int row = 0; row < 200; row++)
                {
                    string cellName = $"I{row + 1}";
                    // Insert "Error" into every 30th row for testing.
                    if ((row + 1) % 30 == 0)
                    {
                        ws.Cells[cellName].PutValue("Error");
                    }
                    else
                    {
                        ws.Cells[cellName].PutValue($"Value {row + 1}");
                    }
                }

                // Save the workbook.
                wb.Save(path, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
