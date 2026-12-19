// Title: Convert an Excel workbook to HTML with BestFit layout and gridlines using Aspose.Cells for .NET (C#)
// Common Searches: c# aspnet convert xlsx to html with bestfit presentation using Aspose.Cells | how to export Excel gridlines to HTML with Aspose.Cells HtmlSaveOptions | Aspose.Cells HtmlSaveOptions PresentationPreference true example | generate HTML from Excel preserving gridlines in C# Aspose.Cells | bestfit layout html export from workbook Aspose.Cells C#
// Tags: Aspose.Cells HtmlSaveOptions PresentationPreference | export Excel gridlines to HTML Aspose.Cells | C# bestfit HTML export using Aspose.Cells | Excel workbook to HTML conversion Aspose.Cells | gridline rendering in HTML output Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlConversion
{
    // The sample loads an Excel workbook, sets HtmlSaveOptions to enable the BestFit presentation preference and to export gridlines, then saves the workbook as an HTML file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPath = "output.html";

            try
            {
                // Load the Excel workbook
                Workbook workbook = new Workbook(inputPath);

                // Create HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Enable the best‑fit presentation preference (more beautiful layout)
                // The property is a boolean; true corresponds to the "BestFit" behavior.
                htmlOptions.PresentationPreference = true;

                // Ensure gridlines are rendered in the generated HTML
                // HtmlSaveOptions provides a flag for exporting gridlines.
                htmlOptions.ExportGridLines = true;

                // Optional: you can also control whether the HTML is saved as a single file.
                // htmlOptions.ExportToSingleFile = true;

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML.\nInput : {inputPath}\nOutput: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
