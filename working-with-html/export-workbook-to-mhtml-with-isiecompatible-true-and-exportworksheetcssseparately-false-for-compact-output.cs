// Title: Create a single‑file MHTML from an Excel workbook with IE‑compatible markup and merged CSS using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to MHTML with IE compatibility | Generate a single MHTML file from an Excel workbook using Aspose.Cells | Save Excel as MHTML without separate CSS files in .NET | How to set ExportWorksheetCSSSeparately false in Aspose.Cells HtmlSaveOptions | Embed images as Base64 when exporting Excel to MHTML with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions MHTML export | IsIECompatible true Aspose.Cells | ExportWorksheetCSSSeparately false Aspose.Cells | ExportImagesAsBase64 MHTML Aspose.Cells | single-file MHTML Excel Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace ExportWorkbookToMhtml
{
    // The example loads an .xlsx workbook, configures HtmlSaveOptions for MHTML with IsIECompatible=true, ExportWorksheetCSSSeparately=false, and ExportImagesAsBase64=true, then saves the workbook as a single .mht file. It also supports command‑line input/output paths and basic error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (default values)
            string inputPath = "input.xlsx";
            string outputPath = "output.mht";

            // Override with command‑line arguments if provided
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            try
            {
                // Verify that the input workbook exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options for MHTML output
                HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.MHtml)
                {
                    // Make the generated MHTML IE‑compatible
                    IsIECompatible = true,

                    // Do not create a separate CSS file for each worksheet (compact output)
                    ExportWorksheetCSSSeparately = false,

                    // Embed images as Base64 to keep everything inside the MHTML file
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as MHTML using the configured options
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully exported to MHTML: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
