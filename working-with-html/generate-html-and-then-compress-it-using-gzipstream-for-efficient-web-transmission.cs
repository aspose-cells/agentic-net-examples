// Title: Compress Aspose.Cells‑generated HTML using GZipStream in C# for fast web delivery
// Common Searches: how to save an Aspose.Cells workbook as compressed HTML with GZipStream in C# | C# code to gzip HTML output from Aspose.Cells for web transmission | using HtmlSaveOptions to export Excel to HTML and then compress with GZipStream | command line tool to convert Excel to gzipped HTML using Aspose.Cells | Aspose.Cells generate HTML and compress it on the fly in .NET
// Tags: Aspose.Cells HTML export with GZipStream compression | HtmlSaveOptions SaveFormat.Html usage in C# | gzip compression of HTML output in .NET | command‑line Excel to gzipped HTML conversion | memory stream to GZipStream for web delivery

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

namespace AsposeCellsHtmlGzipDemo
{
    // The example loads an Excel file with Aspose.Cells, saves it as HTML to a memory stream using HtmlSaveOptions, then writes the HTML data through a GZipStream to create a compressed .gz file suitable for efficient web transmission.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Usage: AsposeCellsHtmlGzipDemo <inputExcelPath> <outputCompressedHtmlPath>");
                    return;
                }

                string inputExcelPath = args[0];
                string outputCompressedHtmlPath = args[1];

                // Verify the input Excel file exists
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Error: The input file \"{inputExcelPath}\" does not exist.");
                    return;
                }

                // Load the workbook from the Excel file
                Workbook workbook = new Workbook(inputExcelPath);

                // Configure HTML save options – we use the HtmlSaveOptions constructor that accepts a SaveFormat
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // Optional: you can customize options here, e.g., htmlOptions.ExportImagesAsBase64 = true;

                // Save the workbook to a memory stream in HTML format
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    workbook.Save(htmlStream, htmlOptions);
                    // Reset the stream position to the beginning before reading
                    htmlStream.Position = 0;

                    // Ensure the directory for the output file exists
                    string outputDir = Path.GetDirectoryName(outputCompressedHtmlPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Create the output file stream and wrap it with GZipStream for compression
                    using (FileStream fileOut = new FileStream(outputCompressedHtmlPath, FileMode.Create, FileAccess.Write))
                    using (GZipStream gzipOut = new GZipStream(fileOut, CompressionMode.Compress))
                    {
                        // Copy the HTML data into the GZipStream
                        htmlStream.CopyTo(gzipOut);
                    }

                    Console.WriteLine($"Successfully compressed HTML from \"{inputExcelPath}\" to \"{outputCompressedHtmlPath}\".");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display details
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
