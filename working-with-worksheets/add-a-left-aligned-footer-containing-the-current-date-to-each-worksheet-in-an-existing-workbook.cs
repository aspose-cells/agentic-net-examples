using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static int Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return 1;
        }

        try
        {
            // Load the existing workbook
            using (Workbook workbook = new Workbook(inputPath))
            {
                // Current date string (you can adjust the format as needed)
                string currentDate = DateTime.Now.ToString("yyyy-MM-dd");

                // Iterate through all worksheets and set the left-aligned footer
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Set left section (index 0) of the footer to the current date
                    sheet.PageSetup.SetFooter(0, currentDate);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }

            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            return 1;
        }
    }
}