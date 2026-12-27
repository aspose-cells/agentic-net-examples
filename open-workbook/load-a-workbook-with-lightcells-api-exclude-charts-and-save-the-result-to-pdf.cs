using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsPdfExample
{
    // Custom LightCells data provider (optional – not required for loading in current API version).
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        public bool IsGatherString() => true;
        public int NextCell() => 1;   // Process every cell.
        public int NextRow() => 1;    // Process every row.
        public void StartCell(Cell cell) { /* No custom logic */ }
        public void StartRow(Row row) { /* No custom logic */ }
        public bool StartSheet(int sheetIndex) => true; // Load all sheets.
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists.
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            try
            {
                // Configure LoadOptions (charts will be removed after loading).
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Load the workbook using the configured options.
                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // Remove charts from all worksheets to emulate chart exclusion.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.Charts.Clear();
                }

                // Prepare PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook to PDF.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook saved to PDF successfully: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}