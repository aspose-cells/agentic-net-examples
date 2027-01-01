// Title: Batch convert Excel workbooks with WordArt to HTML and generate separate CSS files using Aspose.Cells for .NET
// Common Searches: asp.net c# batch export excel files containing WordArt to html with aspose.cells | how to save multiple workbooks as html while preserving WordArt gradients using Aspose.Cells | c# convert all xlsx files in a folder to html with separate css resource folders | asp.net export WordArt shapes to html and create accompanying resource directory | batch process excel to html preserving WordArt styling Aspose.Cells
// Tags: Aspose.Cells batch HTML export | Excel WordArt to HTML conversion | C# generate HTML resource folder | HtmlSaveOptions export images as files | preserve WordArt gradients Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtBatchHtmlExport
{
    // The utility scans a specified input directory for Excel workbooks, logs any WordArt shapes, and uses Aspose.Cells with HtmlSaveOptions to save each workbook as HTML. Images are exported as separate files and CSS resources—including gradient styles—are placed in dedicated folders, enabling batch conversion of multiple files while retaining WordArt appearance.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input and output directories
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            Console.WriteLine($"Input folder : {inputFolder}");
            Console.WriteLine($"Output folder: {outputFolder}");

            // Validate folders
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist -> {inputFolder}");
                return;
            }

            Directory.CreateDirectory(outputFolder);

            // Get all supported Excel files
            string[] excelFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            if (excelFiles.Length == 0)
            {
                Console.WriteLine("No Excel files found in the input folder.");
                return;
            }

            foreach (string filePath in excelFiles)
            {
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xls" && ext != ".xlsm")
                {
                    // Skip non‑Excel files
                    continue;
                }

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Warning: File not found -> {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"\nProcessing file: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // OPTIONAL: Log WordArt shapes (helps verify they are present)
                    LogWordArtShapes(workbook);

                    // Prepare HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Export the whole workbook (all worksheets)
                        ExportActiveWorksheetOnly = false,

                        // Save images as separate files (not Base64)
                        ExportImagesAsBase64 = false
                    };

                    // Determine output paths
                    string fileBaseName = Path.GetFileNameWithoutExtension(filePath);
                    string htmlFilePath = Path.Combine(outputFolder, $"{fileBaseName}.html");

                    // Save the workbook as HTML
                    workbook.Save(htmlFilePath, htmlOptions);

                    Console.WriteLine($"Successfully saved HTML to: {htmlFilePath}");
                    Console.WriteLine("CSS and image resources are stored in the accompanying folder:");
                    Console.WriteLine($"  {Path.GetFileNameWithoutExtension(htmlFilePath)}_files");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{Path.GetFileName(filePath)}'. Exception: {ex.Message}");
                }
            }

            Console.WriteLine("\nBatch conversion completed.");
        }

        private static void LogWordArtShapes(Workbook workbook)
        {
            int totalWordArt = 0;
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (Shape shape in sheet.Shapes)
                {
                    if (shape.IsWordArt)
                    {
                        totalWordArt++;
                        Console.WriteLine($"  WordArt found - Sheet: '{sheet.Name}', Shape: '{shape.Name}', Text: '{shape.HtmlText}'");
                    }
                }
            }

            if (totalWordArt == 0)
            {
                Console.WriteLine("  No WordArt shapes detected in this workbook.");
            }
            else
            {
                Console.WriteLine($"  Total WordArt shapes in workbook: {totalWordArt}");
            }
        }
    }
}
