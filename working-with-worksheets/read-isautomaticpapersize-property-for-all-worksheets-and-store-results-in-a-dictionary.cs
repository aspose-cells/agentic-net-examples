using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace WorksheetPaperSizeReader
{
    class Program
    {
        /// <summary>
        /// Reads the IsAutomaticPaperSize property for every worksheet in a workbook
        /// and stores the results in a dictionary keyed by worksheet name.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: path to the input Excel file.
        /// If omitted, the program looks for "input.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the input file path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Dictionary to hold worksheet name -> IsAutomaticPaperSize value
                Dictionary<string, bool> automaticPaperSizeMap = new Dictionary<string, bool>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the PageSetup of the worksheet
                    PageSetup pageSetup = sheet.PageSetup;

                    // Read the IsAutomaticPaperSize property
                    bool isAutomatic = pageSetup.IsAutomaticPaperSize;

                    // Store the result using the worksheet's name as the key
                    automaticPaperSizeMap[sheet.Name] = isAutomatic;
                }

                // Output the collected results
                Console.WriteLine("IsAutomaticPaperSize values for each worksheet:");
                foreach (KeyValuePair<string, bool> kvp in automaticPaperSizeMap)
                {
                    Console.WriteLine($"  Worksheet \"{kvp.Key}\": {kvp.Value}");
                }

                // (Optional) Save the results to a text file for later inspection
                string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "IsAutomaticPaperSizeResults.txt");
                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    writer.WriteLine("Worksheet,IsAutomaticPaperSize");
                    foreach (KeyValuePair<string, bool> kvp in automaticPaperSizeMap)
                    {
                        writer.WriteLine($"{kvp.Key},{kvp.Value}");
                    }
                }

                Console.WriteLine($"Results have also been written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}