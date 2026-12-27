using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPageBreakRemoval
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input Excel file path and output Excel file path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPageBreakRemoval <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and remove page breaks
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Remove all horizontal page breaks
                    sheet.HorizontalPageBreaks.Clear();

                    // Remove all vertical page breaks
                    sheet.VerticalPageBreaks.Clear();

                    Console.WriteLine($"Cleared page breaks in worksheet \"{sheet.Name}\".");
                }

                // Save the modified workbook to the output path
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}