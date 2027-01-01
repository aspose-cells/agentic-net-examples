// Title: Convert Large HTML Files to XLSX in C# Using Aspose.Cells with MemoryStream and MemoryPreference
// Common Searches: C# convert HTML file to Excel workbook using Aspose.Cells without writing temp files | how to load HTML into Aspose.Cells workbook from a MemoryStream in .NET | Aspose.Cells MemorySetting.MemoryPreference for large HTML to XLSX conversion | stream HTML content to Aspose.Cells and save as XLSX using C# | avoid temporary files when converting HTML to Excel with Aspose.Cells
// Tags: Aspose.Cells load HTML from MemoryStream | MemorySetting.MemoryPreference large HTML conversion | HTML to XLSX conversion C# Aspose.Cells | streaming HTML to Excel workbook | save workbook to MemoryStream Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelMemoryStreamDemo
{
    // The example reads an HTML file into a MemoryStream, sets LoadOptions with LoadFormat.Html and MemorySetting.MemoryPreference, loads the stream into an Aspose.Cells Workbook, assigns the output file name, saves the workbook to another MemoryStream as XLSX, and writes the result to disk, eliminating the need for temporary files during large HTML-to-Excel conversions.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToExcelMemoryStreamDemo <inputHtmlPath> <outputExcelPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputExcelPath = args[1];

            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found: {inputHtmlPath}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Step 1: Load the HTML file into a MemoryStream.
                // ------------------------------------------------------------
                using (FileStream htmlFileStream = new FileStream(inputHtmlPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (MemoryStream htmlMemoryStream = new MemoryStream())
                {
                    // Copy the file stream to the memory stream.
                    // This keeps the whole HTML content in memory, avoiding any temporary files.
                    htmlFileStream.CopyTo(htmlMemoryStream);
                    htmlMemoryStream.Position = 0; // Reset position for reading.

                    // ------------------------------------------------------------
                    // Step 2: Create LoadOptions for HTML and enable memory‑preference mode.
                    // ------------------------------------------------------------
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Html)
                    {
                        // For very large files, prefer memory usage over performance.
                        // This tells Aspose.Cells to use a streaming approach internally.
                        MemorySetting = MemorySetting.MemoryPreference
                    };

                    // ------------------------------------------------------------
                    // Step 3: Load the HTML content into a Workbook from the memory stream.
                    // ------------------------------------------------------------
                    using (Workbook workbook = new Workbook(htmlMemoryStream, loadOptions))
                    {
                        // Optional: set the workbook's file name (helps with relative references inside the HTML).
                        workbook.FileName = Path.GetFileName(outputExcelPath);

                        // ------------------------------------------------------------
                        // Step 4: Save the workbook to another MemoryStream in XLSX format.
                        // ------------------------------------------------------------
                        using (MemoryStream excelMemoryStream = new MemoryStream())
                        {
                            workbook.Save(excelMemoryStream, SaveFormat.Xlsx);
                            excelMemoryStream.Position = 0; // Reset before writing to disk.

                            // ------------------------------------------------------------
                            // Step 5: Write the Excel memory stream to the final output file.
                            // ------------------------------------------------------------
                            using (FileStream outputFileStream = new FileStream(outputExcelPath, FileMode.Create, FileAccess.Write))
                            {
                                excelMemoryStream.CopyTo(outputFileStream);
                            }

                            Console.WriteLine($"HTML successfully converted to Excel and saved to: {outputExcelPath}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
