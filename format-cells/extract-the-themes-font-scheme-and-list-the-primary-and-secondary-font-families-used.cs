using System;
using System.IO;
using Aspose.Cells;

namespace ThemeFontExtractor
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path
            string inputPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Fallback to a default file name in the executable directory
                inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine("Error: No input file specified and default file 'sample.xlsx' was not found.");
                    Console.WriteLine("Usage: ThemeFontExtractor.exe <path-to-workbook.xlsx>");
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Display the workbook's theme name (if any)
                Console.WriteLine("=== Workbook Theme Information ===");
                Console.WriteLine($"Workbook: {Path.GetFileName(inputPath)}");
                Console.WriteLine($"Theme Name: {workbook.Theme ?? "(none)"}");
                Console.WriteLine();

                // List all fonts referenced in the workbook's style pool
                Console.WriteLine("Fonts referenced in the workbook's style pool:");
                Font[] fonts = workbook.GetFonts();
                foreach (Font f in fonts)
                {
                    Console.WriteLine($"- {f.Name}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Helper method to safely print a font family name.
        /// </summary>
        private static void PrintFontFamily(string category, string fontName)
        {
            if (string.IsNullOrEmpty(fontName))
            {
                Console.WriteLine($"  {category}: (not defined)");
            }
            else
            {
                Console.WriteLine($"  {category}: {fontName}");
            }
        }
    }
}