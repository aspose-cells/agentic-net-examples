// Title: Retrieve row 10 range and set its height to 30 points with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# get entire row range and modify height | How to set row 10 height to 30 points using Aspose.Cells .NET | Create a range for a specific row in an Excel workbook with Aspose.Cells | Retrieve row range address in Aspose.Cells C# example | Set row height in points with Aspose.Cells API
// Tags: Aspose.Cells create row range C# | Aspose.Cells set row height points | Aspose.Cells retrieve row range address | Aspose.Cells worksheet row operations | Aspose.Cells row height modification .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowHeightExample
{
    // The example loads or creates an Excel workbook, determines the total column count, creates a range that spans the entire row 10, prints the range address, sets the row's height to 30 points, and saves the workbook using Aspose.Cells for .NET.
    class Program
    {
        static int Main(string[] args)
        {
            try
            {
                // Define input and output file paths
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                // Load an existing workbook if it exists; otherwise create a new one
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook (no input file found).");
                }

                // Access the first worksheet (index 0)
                Worksheet sheet = workbook.Worksheets[0];

                // Row number to work with (Row 10). Aspose.Cells uses zero‑based indexing.
                int rowIndex = 9; // Row 10

                // ------------------------------------------------------------
                // Retrieve the entire row range for row 10
                // ------------------------------------------------------------
                // Determine the number of columns that exist in the sheet.
                // MaxColumn returns the last column index that contains data.
                // Adding 1 gives the total column count. If the sheet is empty,
                // we default to a reasonable number (e.g., 10 columns) so the range is valid.
                int totalColumns = sheet.Cells.MaxColumn + 1;
                if (totalColumns == 0)
                {
                    totalColumns = 10; // default width for an empty sheet
                }

                // Create a range that spans the whole row.
                // Parameters: startRow, startColumn, totalRows, totalColumns
                Aspose.Cells.Range rowRange = sheet.Cells.CreateRange(rowIndex, 0, 1, totalColumns);

                // Output the address of the retrieved range for verification
                Console.WriteLine($"Row 10 range address: {rowRange.RefersTo}");

                // ------------------------------------------------------------
                // Set the height of the entire row to 30 points
                // ------------------------------------------------------------
                // Height is specified in points (1 point = 1/72 inch)
                double newHeight = 30.0;
                sheet.Cells.SetRowHeight(rowIndex, newHeight);
                Console.WriteLine($"Set height of row 10 to {newHeight} points.");

                // Save the workbook with the changes
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                return 0; // success
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1; // indicate failure
            }
        }
    }
}
