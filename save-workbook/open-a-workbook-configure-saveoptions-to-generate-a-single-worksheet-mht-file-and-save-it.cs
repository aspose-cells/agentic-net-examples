using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMhtSingleWorksheet
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsx";
            string outputPath = "single_sheet_output.mht";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook from file
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook contains no worksheets.");
                    return;
                }

                // Set the first worksheet as the active one (index 0)
                workbook.Worksheets.ActiveSheetIndex = 0;

                // Configure save options for MHT (MHTML) format.
                HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.MHtml)
                {
                    // Export only the active worksheet (single sheet)
                    ExportActiveWorksheetOnly = true,

                    // Embed images as base64 to keep the MHT self‑contained
                    ExportImagesAsBase64 = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a single‑worksheet MHT file.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}