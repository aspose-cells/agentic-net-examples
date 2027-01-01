// Title: Saving an Excel workbook as HTML with Aspose.Cells: set HtmlSaveOptions.PageTitle to the workbook's file name
// Common Searches: Aspose.Cells C# set HtmlSaveOptions.PageTitle to workbook file name | Convert .xlsx to .html using Aspose.Cells and use Excel file name as HTML title | How to assign Workbook.FileName to HtmlSaveOptions.PageTitle in Aspose.Cells .NET | C# example for customizing HTML page title during Excel to HTML export with Aspose.Cells | Aspose.Cells save workbook as HTML with custom page title based on source file
// Tags: HtmlSaveOptions page title setting | Excel workbook to HTML export Aspose.Cells | Workbook.FileName property for HTML title | C# Aspose.Cells HTML export customization | Dynamic HTML title based on source file

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlTitleDemo
{
    // Loads an Excel workbook, sets its FileName property to the source file name, configures HtmlSaveOptions.PageTitle with that name, and saves the workbook as HTML so the generated page displays the workbook's filename as the HTML title.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            // Use the first command‑line argument if supplied; otherwise default to "SampleWorkbook.xlsx".
            string inputPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The workbook file \"{inputPath}\" does not exist.");
                return;
            }

            // Derive the output HTML file name – same name as the workbook but with .html extension.
            string outputPath = Path.ChangeExtension(inputPath, ".html");

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook's FileName property reflects the source file.
                workbook.FileName = Path.GetFileName(inputPath);

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Set the HTML page title to the workbook's file name.
                    PageTitle = workbook.FileName
                };

                // Save the workbook as HTML using the configured options.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully saved as HTML to \"{outputPath}\".");
                Console.WriteLine($"HTML page title set to: \"{htmlOptions.PageTitle}\"");
            }
            catch (Exception ex)
            {
                // Handle any unexpected errors.
                Console.WriteLine("An error occurred while converting the workbook to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
