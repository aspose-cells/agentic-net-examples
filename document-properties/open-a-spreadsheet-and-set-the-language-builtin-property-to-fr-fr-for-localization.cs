// Title: How to set the Built‑In Language property to French (fr‑FR) in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set workbook built‑in Language property to fr-FR | How to change Excel file locale to French with Aspose.Cells .NET | Set document language metadata in an XLSX using Aspose.Cells C# | Aspose.Cells example for updating BuiltInDocumentProperties.Language | Programmatically set Excel workbook language to French in .NET
// Tags: Aspose.Cells set built‑in language property | C# update Excel document language metadata | Workbook BuiltInDocumentProperties.Language example | Save Excel workbook with locale fr-FR using Aspose | Aspose.Cells localization of XLSX files

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace SetLanguageProperty
{
    // This C# example loads an existing Excel file or creates a new workbook, sets the Built‑In Language property to "fr-FR" via the BuiltInDocumentProperties collection, and saves the workbook as an XLSX, demonstrating how to localize Excel files with Aspose.Cells.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }
            }
            else
            {
                // No input supplied – create a new workbook in memory
                inputPath = null;
                Console.WriteLine("No input file specified. A new workbook will be created.");
            }

            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                // Default output file name
                outputPath = "output.xlsx";
                Console.WriteLine($"No output file specified. Using default \"{outputPath}\".");
            }

            try
            {
                Workbook workbook;

                if (inputPath != null)
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Set the built‑in Language property to French (France)
                BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;
                builtInProps.Language = "fr-FR";
                Console.WriteLine("Set BuiltInDocumentProperties.Language to \"fr-FR\".");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
