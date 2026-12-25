using System;
using System.IO;
using Aspose.Cells;

namespace SetDefaultColumnWidthDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// The program sets the default column width of every worksheet in a workbook to 12 characters.
        /// If an input Excel file path is supplied as the first command‑line argument, that file is loaded;
        /// otherwise a new workbook is created with a single worksheet.
        /// The resulting workbook is saved as "Result.xlsx" in the same folder as the executable.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – full path to an existing Excel file to modify.
        /// </param>
        static void Main(string[] args)
        {
            // Path to the workbook that will be processed.
            string inputPath = null;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }

            // Output file – always written to the executable's directory.
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Result.xlsx");

            try
            {
                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a new workbook.");
                    workbook = new Workbook(); // creates a workbook with one default worksheet
                }

                // Iterate through all worksheets and set the default column width.
                // The StandardWidth property is expressed in characters (the width of the digit '0' in the default font).
                const double desiredWidthInChars = 12.0;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Setting default column width for worksheet \"{sheet.Name}\" to {desiredWidthInChars} characters.");
                    sheet.Cells.StandardWidth = desiredWidthInChars;
                }

                // Save the modified workbook.
                Console.WriteLine($"Saving result to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – report the full exception details.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.ToString());
                Environment.ExitCode = 1;
            }
        }
    }
}