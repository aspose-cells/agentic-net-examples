using System;
using System.IO;
using Aspose.Cells;

namespace ProtectWorkbookIfNotSecured
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: ProtectWorkbookIfNotSecured.exe <inputFilePath> <outputFilePath> <password>
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ProtectWorkbookIfNotSecured.exe <inputFilePath> <outputFilePath> <password>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string password = args[2];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(inputPath)}");

                // Check if the workbook structure/window is already protected
                if (workbook.Settings.IsProtected)
                {
                    Console.WriteLine("Workbook is already protected (structure/window). Skipping workbook protection.");
                }
                else
                {
                    // Protect the workbook (structure and windows) with the supplied password
                    workbook.Protect(ProtectionType.All, password);
                    Console.WriteLine("Workbook protection applied.");
                }

                // Iterate through each worksheet and protect if not already protected
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.IsProtected)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" is already protected. Skipping.");
                    }
                    else
                    {
                        // Protect the worksheet with all protection types and the same password
                        sheet.Protect(ProtectionType.All, password, string.Empty);
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" protected.");
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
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