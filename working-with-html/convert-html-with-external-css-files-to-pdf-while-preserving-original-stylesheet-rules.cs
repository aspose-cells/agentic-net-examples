// Title: Convert an HTML file with external CSS to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML page with linked CSS to PDF | How to load HTML with external stylesheet into an Aspose.Cells workbook | Aspose.Cells preserve CSS styles when saving HTML as PDF in .NET | Using HtmlLoadOptions and PdfSaveOptions to export HTML to PDF with Aspose.Cells | Command‑line tool for converting HTML + CSS to PDF using Aspose.Cells C#
// Tags: Aspose.Cells HtmlLoadOptions external stylesheet | Aspose.Cells HTML to PDF conversion | C# load HTML workbook with CSS | PdfSaveOptions one‑page‑per‑sheet setting | command‑line HTML to PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConverter
{
    // A C# console application that validates input paths, loads an HTML file (including linked CSS) into an Aspose.Cells Workbook via HtmlLoadOptions, and saves it as a PDF using PdfSaveOptions, handling errors and creating the output directory as needed.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Usage: HtmlToPdfConverter <inputHtmlPath> <outputPdfPath>");
                    return;
                }

                string htmlPath = args[0];
                string pdfPath = args[1];

                // Verify input HTML file exists
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                    return;
                }

                // Ensure the output directory exists
                string pdfDirectory = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(pdfDirectory) && !Directory.Exists(pdfDirectory))
                {
                    Directory.CreateDirectory(pdfDirectory);
                }

                // Load HTML with default options (external resources are handled automatically)
                HtmlLoadOptions loadOptions = new HtmlLoadOptions(LoadFormat.Html);

                Workbook workbook;
                try
                {
                    // Load the HTML file into a workbook
                    workbook = new Workbook(htmlPath, loadOptions);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine("Failed to load HTML file:");
                    Console.WriteLine(loadEx.Message);
                    return;
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                try
                {
                    // Save the workbook as PDF
                    workbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"Successfully converted '{htmlPath}' to PDF at '{pdfPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save PDF:");
                    Console.WriteLine(saveEx.Message);
                }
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
