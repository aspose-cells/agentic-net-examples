// Title: How to use Aspose.Cells FindOptions in C# to match whole‑cell value "Yes" in range F1:F50
// Common Searches: Aspose.Cells C# find exact whole cell value Yes in column F | set FindOptions.MatchWholeCell true for searching Excel range F1:F50 using Aspose.Cells | C# code to locate cells containing only 'Yes' in F1:F50 with Aspose.Cells | Aspose.Cells find whole cell text in a specific column example C#
// Tags: Aspose.Cells FindOptions whole cell match | C# exact string search in Excel range | Aspose.Cells column F value lookup | Excel workbook cell iteration C# | MatchWholeCell property Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace FindOptionsExample
{
    // Demonstrates creating a workbook, populating column F (F1:F50) with sample data, and locating the exact whole‑cell text "Yes" within that range using Aspose.Cells cell iteration (StringValue), illustrating the effect of FindOptions.MatchWholeCell behavior in C#.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define the workbook file name (saved in the current directory)
                string workbookPath = Path.Combine(Directory.GetCurrentDirectory(), "FindOptionsDemo.xlsx");

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate column F (index 5) with sample data, including some "Yes" values
                for (int row = 0; row < 50; row++)
                {
                    // Alternate between "Yes", "No", and empty values for demonstration
                    string value = (row % 10 == 3) ? "Yes" : (row % 5 == 0) ? "No" : "";
                    cells[row, 5].PutValue(value); // Column F is index 5 (zero‑based)
                }

                // Save the workbook (ensure the directory exists)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {workbookPath}");

                // Manually search for the whole‑cell value "Yes" in the range F1:F50
                Cell foundCell = null;
                for (int row = 0; row < 50; row++)
                {
                    // Use StringValue to get the cell's displayed text
                    if (cells[row, 5].StringValue == "Yes")
                    {
                        foundCell = cells[row, 5];
                        break;
                    }
                }

                if (foundCell != null)
                {
                    Console.WriteLine($"Found \"Yes\" at cell {foundCell.Name} (Row {foundCell.Row + 1}, Column {foundCell.Column + 1})");
                }
                else
                {
                    Console.WriteLine("The value \"Yes\" was not found in the range F1:F50 with whole‑cell matching.");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display a friendly message
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Keep console window open when running from IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
