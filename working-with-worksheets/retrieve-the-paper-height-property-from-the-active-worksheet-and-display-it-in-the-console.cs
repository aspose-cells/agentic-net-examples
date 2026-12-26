using System;
using Aspose.Cells;

namespace RetrievePaperHeightDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook (you can also load an existing file)
                // Example: Workbook workbook = new Workbook("input.xlsx");
                Workbook workbook = new Workbook();

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Get the active worksheet
                Worksheet activeWorksheet = workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex];
                // Alternatively: Worksheet activeWorksheet = workbook.Worksheets.ActiveSheet;

                // Retrieve the paper height from the worksheet's PageSetup
                // PaperHeight is expressed in points (1 point = 1/72 inch)
                double paperHeight = activeWorksheet.PageSetup.PaperHeight;

                // Display the retrieved paper height
                Console.WriteLine($"Active Worksheet: \"{activeWorksheet.Name}\"");
                Console.WriteLine($"Paper Height: {paperHeight} points");

                // Optional: Show the equivalent size in inches for easier interpretation
                double inches = paperHeight / 72.0;
                Console.WriteLine($"Paper Height: {inches:F2} inches");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while retrieving the paper height:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}