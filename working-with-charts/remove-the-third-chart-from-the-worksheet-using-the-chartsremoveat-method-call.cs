using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for the input and output Excel files
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Display the number of charts before removal
            int initialChartCount = worksheet.Charts.Count;
            Console.WriteLine($"Initial chart count: {initialChartCount}");

            // Ensure there are at least three charts to remove the third one
            if (initialChartCount < 3)
            {
                Console.WriteLine("The worksheet contains fewer than three charts. No chart will be removed.");
            }
            else
            {
                // Charts collection is zero‑based; index 2 corresponds to the third chart
                worksheet.Charts.RemoveAt(2);
                Console.WriteLine("Third chart removed successfully.");

                // Display the number of charts after removal
                Console.WriteLine($"Updated chart count: {worksheet.Charts.Count}");
            }

            // Save the modified workbook to the output file
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}