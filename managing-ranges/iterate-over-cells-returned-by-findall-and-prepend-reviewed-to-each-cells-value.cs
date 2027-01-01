// Title: Prepend "Reviewed:" to Excel cells containing a given string using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# prepend text to cells that match a search string | C# find all cells containing a keyword and add a prefix in an Excel workbook | How to modify cell values while iterating over the used range with Aspose.Cells | Add "Reviewed:" label to matching cells in .NET using Aspose.Cells | Programmatically update Excel cells based on case‑insensitive text search in C#
// Tags: prepend prefix to cells Aspose.Cells | search and replace cell content C# | iterate over used range Excel | case-insensitive cell lookup .NET | save updated workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace FindAllPrependDemo
{
    // The example loads an Excel workbook, scans every used cell in the first worksheet, and for each cell whose text contains the supplied search string (case‑insensitive) it prepends "Reviewed:" to the existing value before saving the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: FindAllPrependDemo.exe <input.xlsx> <searchText>");
                return;
            }

            string inputPath = args[0];
            string searchText = args[1];
            string outputPath = "Reviewed_" + Path.GetFileName(inputPath);

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (modify index if needed)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Iterate through used cells and prepend "Reviewed:" where the search text is found
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        string currentValue = cell.StringValue;

                        if (!string.IsNullOrEmpty(currentValue) &&
                            currentValue.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            cell.PutValue("Reviewed:" + currentValue);
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
