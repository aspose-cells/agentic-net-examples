// Title: Convert HTML to PDF with active hyperlinks using Aspose.Cells for .NET (C#)
// Common Searches: c# convert html file to pdf preserving clickable links with Aspose.Cells | aspnet load html into workbook and export to pdf with active hyperlinks | aspose.cells pdfsaveoptions keep hyperlinks when saving html as pdf | how to ensure hyperlinks remain clickable after converting html to pdf in .net | example code for html to pdf conversion using Aspose.Cells workbook
// Tags: Aspose.Cells HTML to PDF conversion | hyperlink preservation in PDF export | PdfSaveOptions hyperlink support | HtmlLoadOptions workbook initialization | C# convert HTML to PDF with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConverter
{
    // A C# console program that validates input arguments, loads an HTML file into an Aspose.Cells Workbook via HtmlLoadOptions, configures PdfSaveOptions, creates the output directory if needed, and saves the workbook as a PDF while preserving and making all hyperlinks clickable.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Incorrect number of arguments.");
                    Console.WriteLine("Usage: HtmlToPdfConverter.exe <inputHtmlPath> <outputPdfPath>");
                    return;
                }

                string inputHtmlPath = args[0];
                string outputPdfPath = args[1];

                // Verify input file exists
                if (!File.Exists(inputHtmlPath))
                {
                    Console.WriteLine($"Input HTML file not found: {inputHtmlPath}");
                    return;
                }

                // Load the HTML file into a Workbook.
                // HtmlLoadOptions can be used for additional settings if needed.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputHtmlPath, loadOptions);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine("Failed to load HTML file:");
                    Console.WriteLine(loadEx.Message);
                    return;
                }

                // Configure PDF save options.
                // Hyperlinks are exported by default; additional options can be set here.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep the original layout (one page per sheet = false).
                    OnePagePerSheet = false
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF.
                try
                {
                    workbook.Save(outputPdfPath, pdfOptions);
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save PDF file:");
                    Console.WriteLine(saveEx.Message);
                    return;
                }

                Console.WriteLine($"HTML file \"{inputHtmlPath}\" successfully converted to PDF \"{outputPdfPath}\".");
                Console.WriteLine("Hyperlinks have been preserved and are clickable in the resulting PDF.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
