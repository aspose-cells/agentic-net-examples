// Title: How to load an Excel workbook, update every cell in a named range, and save as a new file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# update every cell in a named range and save as new workbook | C# code to modify a named range in an existing Excel file using Aspose.Cells | How to read Report.xlsx, change MyRange values, and export ReportUpdated.xlsx with Aspose.Cells | Bulk replace values in a named range with Aspose.Cells for .NET | Retrieve named range by name and write values using Aspose.Cells C# example
// Tags: Aspose.Cells load workbook C# | Aspose.Cells GetRangeByName usage | Aspose.Cells bulk cell update named range | Aspose.Cells save workbook as Xlsx | Aspose.Cells modify named range values

using System;
using Aspose.Cells;

namespace ReportUpdater
{
    // The sample program loads Report.xlsx with Aspose.Cells, obtains the named range "MyRange" via GetRangeByName, sets each cell in that range to the string "Updated", and then saves the modified workbook as ReportUpdated.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "Report.xlsx";
            const string outputFile = "ReportUpdated.xlsx";
            const string namedRangeName = "MyRange"; // change to the actual named range in the workbook

            try
            {
                // Verify input file exists
                if (!System.IO.File.Exists(inputFile))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully.");

                // Retrieve the named range (use fully qualified type to avoid ambiguity with System.Range)
                Aspose.Cells.Range namedRange = workbook.Worksheets.GetRangeByName(namedRangeName);
                if (namedRange == null)
                {
                    Console.Error.WriteLine($"Error: Named range \"{namedRangeName}\" was not found in the workbook.");
                    return;
                }

                Console.WriteLine($"Named range \"{namedRangeName}\" found. Address: {namedRange.RefersTo}");

                // Modify the values inside the named range.
                // For demonstration, set every cell in the range to the string "Updated".
                int rowCount = namedRange.RowCount;
                int columnCount = namedRange.ColumnCount;

                for (int row = 0; row < rowCount; row++)
                {
                    for (int col = 0; col < columnCount; col++)
                    {
                        // PutValue overwrites any existing content (value, formula, etc.)
                        namedRange[row, col].PutValue("Updated");
                    }
                }

                Console.WriteLine($"All cells in named range \"{namedRangeName}\" have been updated.");

                // Save the modified workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
