using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input Excel file and the output HTML file.
            // Adjust these paths as needed for your environment.
            string inputFile = "input.xlsx";
            string outputFile = "output.html";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: The input file \"{inputFile}\" was not found.");
                    return;
                }

                // Load the existing workbook.
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine("Workbook loaded successfully.");

                // The ShowZeroValues property is not available in the current Aspose.Cells version.
                // If needed, configure zero‑value display through other workbook settings.

                // Export the workbook to an HTML page.
                workbook.Save(outputFile, SaveFormat.Html);
                Console.WriteLine($"Workbook exported to HTML successfully: \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}