// Title: Convert a local HTML file to PDF with Aspose.Cells for .NET using default save options (C#)
// Common Searches: C# Aspose.Cells convert HTML workbook to PDF with default settings | How to load an HTML file into Aspose.Cells Workbook and save as PDF in .NET | Aspose.Cells LoadOptions for HTML format example in C# | Saving an Aspose.Cells workbook as PDF without custom options | Check file existence before converting HTML to PDF using Aspose.Cells
// Tags: LoadOptions with LoadFormat.Html in Aspose.Cells | Workbook.Save method for PDF output | File.Exists validation in C# conversion workflow | HTML workbook loading for PDF generation | Default PDF save settings in Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample verifies the input HTML file exists, loads it into an Aspose.Cells Workbook using LoadOptions set to LoadFormat.Html, and then saves the workbook as a PDF with the default PDF save options, handling any exceptions that may occur.
class Program
{
    static void Main(string[] args)
    {
        // Define input HTML file and output PDF file paths.
        string inputHtmlPath = "input.html";
        string outputPdfPath = "output.pdf";

        // Verify that the input file exists.
        if (!File.Exists(inputHtmlPath))
        {
            Console.WriteLine($"Error: The input file \"{inputHtmlPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the HTML file into a Workbook using LoadOptions for HTML format.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

            // Save the workbook as PDF using default PDF save options.
            workbook.Save(outputPdfPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully converted \"{inputHtmlPath}\" to PDF at \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred during conversion: {ex.Message}");
        }
    }
}
