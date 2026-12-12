// Title: Perform a case‑sensitive search in range E1:E100 using Aspose.Cells FindOptions (C#)
// Common Searches: Aspose.Cells C# find text case sensitive in column E rows 1 to 100 | How to limit Find method to range E1:E100 with case sensitivity in Aspose.Cells | C# example using FindOptions to search for exact match in a specific Excel range | Search for a value in an Excel worksheet using Aspose.Cells with case‑sensitive option | Find cell containing specific string in range E1:E100 using Aspose.Cells C#
// Tags: FindOptions case-sensitive search Aspose.Cells | search specific range Excel C# Aspose.Cells | cell value lookup within E1:E100 Aspose.Cells | Aspose.Cells Find method whole content match | Excel worksheet text search case sensitive C#

using System;
using System.IO;
using Aspose.Cells;

namespace FindOptionsDemo
{
    // The sample loads an Excel workbook, configures FindOptions for a case‑sensitive, whole‑cell value search, starts from cell E1, and uses the Find method to locate the target text only within the E1:E100 range, reporting the cell address if found.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file. Adjust the path as needed.
            const string inputFile = "sample.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure FindOptions for a case‑sensitive search.
                FindOptions findOptions = new FindOptions
                {
                    // Search only cell values.
                    LookInType = LookInType.Values,

                    // Match the whole content of the cell.
                    LookAtType = LookAtType.EntireContent,

                    // Enable case‑sensitive comparison.
                    CaseSensitive = true
                };

                // The text you want to find.
                const string textToFind = "TargetValue";

                // Start the search from the first cell of the desired range (E1).
                Cell startCell = worksheet.Cells["E1"];

                // Perform the search.
                Cell foundCell = worksheet.Cells.Find(textToFind, startCell, findOptions);

                // Verify that the found cell is within the required range (E1:E100).
                if (foundCell != null && foundCell.Column == 4 && foundCell.Row <= 99)
                {
                    Console.WriteLine($"Text \"{textToFind}\" found at address: {foundCell.Name}");
                }
                else
                {
                    Console.WriteLine($"Text \"{textToFind}\" was not found in the range E1:E100 (case‑sensitive).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
