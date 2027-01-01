using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input workbook path
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        // Determine the output workbook path
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets (you can limit to a specific one if needed)
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Access the PageSetup object
                PageSetup pageSetup = sheet.PageSetup;

                // Retrieve the FitToPagesWide setting (0 means "fit to all pages")
                int fitToPagesWide = pageSetup.FitToPagesWide;

                // Determine the total number of columns in the worksheet.
                // Cells.MaxColumn returns the zero‑based index of the last column that contains data.
                // Adding 1 gives the count of columns that actually exist.
                int totalColumns = sheet.Cells.MaxColumn + 1;

                Console.WriteLine($"Worksheet \"{sheet.Name}\":");
                Console.WriteLine($"  FitToPagesWide = {fitToPagesWide}");
                Console.WriteLine($"  Total columns (with data) = {totalColumns}");

                // Validation: FitToPagesWide must not exceed totalColumns (unless it is 0, which means "fit to all")
                if (fitToPagesWide > 0 && fitToPagesWide > totalColumns)
                {
                    Console.WriteLine($"  Warning: FitToPagesWide ({fitToPagesWide}) exceeds the number of columns ({totalColumns}).");
                    // Adjust the value to the maximum allowed (totalColumns)
                    pageSetup.FitToPagesWide = totalColumns;
                    Console.WriteLine($"  Adjusted FitToPagesWide to {totalColumns}.");
                }
                else
                {
                    Console.WriteLine("  FitToPagesWide is within the valid range.");
                }
            }

            // Save the workbook (overwrites if the same path is used)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}