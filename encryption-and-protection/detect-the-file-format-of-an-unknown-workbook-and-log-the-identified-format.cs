using System;
using System.IO;
using Aspose.Cells;

namespace DetectWorkbookFormat
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Detects the file format of a workbook and logs the result.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: path to the workbook file.
        /// If omitted, the program will prompt for a path.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine the file path either from args or user input.
                string filePath = GetFilePath(args);

                // Verify that the file exists before attempting to load.
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"Error: File not found – \"{filePath}\"");
                    Environment.Exit(1);
                }

                // Load the workbook. The constructor automatically detects the format.
                using (Workbook workbook = new Workbook(filePath))
                {
                    // Retrieve the detected format.
                    FileFormatType format = workbook.FileFormat;

                    // Log the identified format.
                    Console.WriteLine($"File \"{Path.GetFileName(filePath)}\" detected as format: {format}");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and log them.
                Console.Error.WriteLine($"An error occurred while detecting the workbook format: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Retrieves the workbook file path from command‑line arguments or prompts the user.
        /// If no path is supplied, a temporary workbook is created and its path is returned.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        /// <returns>Absolute path to the workbook file.</returns>
        private static string GetFilePath(string[] args)
        {
            if (args != null && args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                return Path.GetFullPath(args[0]);
            }

            Console.Write("Enter the full path to the workbook file (or press Enter to use a temporary file): ");
            string input = Console.ReadLine();

            if (string.IsNullOrWhiteSpace(input))
            {
                // Create a temporary workbook when no path is provided.
                string tempPath = Path.Combine(Path.GetTempPath(), "TempWorkbook.xlsx");
                using (Workbook tempWb = new Workbook())
                {
                    tempWb.Worksheets[0].Cells["A1"].PutValue("Temporary workbook");
                    tempWb.Save(tempPath);
                }

                Console.WriteLine($"No path provided. Created temporary workbook at \"{tempPath}\".");
                return tempPath;
            }

            return Path.GetFullPath(input.Trim());
        }
    }
}