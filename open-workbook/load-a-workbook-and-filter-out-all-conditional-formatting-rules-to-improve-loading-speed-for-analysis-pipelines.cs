using System;
using System.IO;
using Aspose.Cells;

namespace ConditionalFormattingFilterDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: ConditionalFormattingFilterDemo.exe <inputFilePath> [outputFilePath]
        /// If outputFilePath is omitted, the workbook will be saved as "filtered_<inputFileName>" in the same directory.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Input file path is required.");
                Console.WriteLine("Usage: ConditionalFormattingFilterDemo.exe <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                string directory = Path.GetDirectoryName(inputPath) ?? string.Empty;
                string filename = Path.GetFileNameWithoutExtension(inputPath);
                string extension = Path.GetExtension(inputPath);
                outputPath = Path.Combine(directory, $"filtered_{filename}{extension}");
            }

            try
            {
                // Load the workbook without any special load options.
                Workbook workbook = new Workbook(inputPath);

                // Remove all conditional formatting rules from each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.ConditionalFormattings.Clear();
                }

                Console.WriteLine($"Workbook loaded from \"{inputPath}\" and conditional formatting removed.");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"  Sheet {i + 1}: {workbook.Worksheets[i].Name}");
                }

                // Save the cleaned workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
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