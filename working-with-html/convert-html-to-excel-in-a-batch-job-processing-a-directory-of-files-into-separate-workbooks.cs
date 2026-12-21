// Title: C# batch program to convert a folder of HTML/HTM files into separate XLSX workbooks using Aspose.Cells
// Common Searches: C# Aspose.Cells convert all .html files in a directory to .xlsx | How to process a folder of HTML files and save each as an Excel workbook in .NET | Batch HTML to Excel conversion using Aspose.Cells with command‑line arguments | Automate conversion of multiple HTML pages to separate Excel files in C# | Aspose.Cells HtmlLoadOptions for bulk conversion of HTML files to XLSX
// Tags: batch html to xlsx conversion Aspose.Cells | load html into Workbook Aspose.Cells | save workbook as xlsx Aspose.Cells | directory enumeration of html files C# | command‑line folder processing Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelBatch
{
    // A console application that accepts an input folder (and optional output folder), creates the output directory, enumerates all .html and .htm files in the specified folder, loads each file into an Aspose.Cells Workbook (optionally using HtmlLoadOptions), saves each workbook as an .xlsx file with the same base name, and logs conversion results and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Invalid arguments.");
                Console.WriteLine("Usage: HtmlToExcelBatch.exe <inputFolder> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            string outputFolder = args.Length == 2 ? args[1] : Path.Combine(inputFolder, "Converted");
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output folder '{outputFolder}': {ex.Message}");
                return;
            }

            // Get all HTML files (including .htm) in the input folder (non‑recursive)
            string[] htmlFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;
            foreach (string filePath in htmlFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".html" && extension != ".htm")
                {
                    continue; // skip non‑HTML files
                }

                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                string outputFilePath = Path.Combine(outputFolder, fileNameWithoutExt + ".xlsx");

                try
                {
                    // Load the HTML file into a Workbook.
                    // Aspose.Cells automatically detects HTML format.
                    Workbook workbook = new Workbook(filePath);

                    // Optional: you can adjust load options via HtmlLoadOptions if needed.
                    // Example:
                    // HtmlLoadOptions loadOptions = new HtmlLoadOptions
                    // {
                    //     ConvertToNumber = true,
                    //     PreserveCellFormatting = true
                    // };
                    // Workbook workbook = new Workbook(filePath, loadOptions);

                    // Save the workbook as XLSX.
                    workbook.Save(outputFilePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Converted: '{Path.GetFileName(filePath)}' -> '{Path.GetFileName(outputFilePath)}'");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Batch conversion completed. {processedCount} file(s) converted.");
            Console.WriteLine($"Output folder: {outputFolder}");
        }
    }
}
