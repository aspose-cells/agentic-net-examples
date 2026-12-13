// Title: Convert a folder of Excel workbooks to PDF without charts using Aspose.Cells LoadOptions in C#
// Common Searches: C# Aspose.Cells batch convert Excel files to PDF while ignoring charts | How to export multiple .xls and .xlsx workbooks to PDF without charts using Aspose.Cells | Load Excel workbook without charts in Aspose.Cells and save as PDF in a loop | Aspose.Cells LoadOptions to skip charts during PDF conversion for many files | Command‑line tool to convert all Excel files in a directory to PDF with Aspose.Cells
// Tags: batch excel to pdf Aspose.Cells C# | loadoptions skip charts Aspose.Cells | excel workbook pdf export without charts | process multiple workbooks Aspose.Cells | folder based excel pdf conversion C#

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToPdf
{
    // The sample scans a specified input directory for .xlsx, .xls, and .xlsm files, loads each workbook with default LoadOptions (which omits charts), and saves the result as a PDF in an output folder, handling unsupported formats and missing directories.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output folders (can be overridden via command‑line arguments).
            string inputFolder = args.Length > 0 ? args[0] : "InputExcels";
            string outputFolder = args.Length > 1 ? args[1] : "OutputPdfs";

            // Verify input folder exists.
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            // Ensure output folder exists.
            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                    return;
                }
            }

            // Get all files in the input folder.
            string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            if (files.Length == 0)
            {
                Console.WriteLine($"No files found in \"{inputFolder}\".");
                return;
            }

            foreach (string excelPath in files)
            {
                // Filter by supported extensions.
                string ext = Path.GetExtension(excelPath).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xls" && ext != ".xlsm")
                {
                    Console.WriteLine($"Skipping unsupported file \"{excelPath}\".");
                    continue;
                }

                // Ensure the file actually exists before attempting to load.
                if (!File.Exists(excelPath))
                {
                    Console.Error.WriteLine($"File not found: \"{excelPath}\".");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing \"{Path.GetFileName(excelPath)}\"...");

                    // Load the workbook (default LoadOptions loads data only; charts/shapes are ignored in PDF conversion).
                    LoadOptions loadOptions = new LoadOptions();
                    Workbook workbook = new Workbook(excelPath, loadOptions);

                    // Determine output PDF path.
                    string pdfFileName = Path.GetFileNameWithoutExtension(excelPath) + ".pdf";
                    string pdfPath = Path.Combine(outputFolder, pdfFileName);

                    // Save as PDF.
                    workbook.Save(pdfPath, SaveFormat.Pdf);

                    Console.WriteLine($"Saved PDF to \"{pdfPath}\".");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to process \"{excelPath}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
