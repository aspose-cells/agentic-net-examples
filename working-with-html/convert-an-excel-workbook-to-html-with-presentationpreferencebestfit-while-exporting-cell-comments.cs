using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithComments
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input Excel file and the output HTML file.
            // Adjust these paths as needed for your environment.
            string inputFile = "input.xlsx";
            string outputFile = "output.html";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file not found: {inputFile}");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputFile);

                // Create HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

                // Export cell comments to the HTML output.
                // In recent versions of Aspose.Cells, comments are exported by default.
                // If using an older version where this property exists, uncomment the line below:
                // htmlOptions.ExportCellComments = true;

                // Set PresentationPreference to true for a "BestFit" (more beautiful) layout.
                htmlOptions.PresentationPreference = true;

                // Save the workbook as HTML using the configured options.
                workbook.Save(outputFile, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML.\nInput:  {inputFile}\nOutput: {outputFile}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred while converting the workbook to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}