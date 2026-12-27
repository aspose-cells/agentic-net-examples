using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1 || args.Length > 2)
        {
            Console.WriteLine("Usage: Program <input_folder_path> [output_folder_path]");
            return;
        }

        string inputFolder = args[0];
        string outputFolder = args.Length == 2 ? args[1] : inputFolder;

        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
            return;
        }

        if (!Directory.Exists(outputFolder))
        {
            try
            {
                Directory.CreateDirectory(outputFolder);
                Console.WriteLine($"Created output folder \"{outputFolder}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                return;
            }
        }

        string[] xlsmFiles = Directory.GetFiles(inputFolder, "*.xlsm", SearchOption.TopDirectoryOnly);
        if (xlsmFiles.Length == 0)
        {
            Console.WriteLine("No XLSM files found in the specified input folder.");
            return;
        }

        Console.WriteLine($"Found {xlsmFiles.Length} XLSM file(s). Starting conversion...");

        foreach (string xlsmPath in xlsmFiles)
        {
            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(xlsmPath);

                // Configure PDF save options with MinimumSize optimization
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OptimizationType = PdfOptimizationType.MinimumSize
                };

                // Determine output PDF path
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(xlsmPath);
                string pdfPath = Path.Combine(outputFolder, fileNameWithoutExt + ".pdf");

                // Save as PDF
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{Path.GetFileName(xlsmPath)}\" to \"{Path.GetFileName(pdfPath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to convert \"{Path.GetFileName(xlsmPath)}\": {ex.Message}");
            }
        }

        Console.WriteLine("Batch conversion completed.");
    }
}