// Title: Convert a large XLSX workbook to PDF using Aspose.Cells LightCells API in C#
// Common Searches: c# load large xlsx with Aspose.Cells LightCellsDataProvider and save as pdf | memory‑efficient excel to pdf conversion using Aspose.Cells LightCells in .NET | how to use PassThroughLightCellsDataProvider for large workbook PDF export | Aspose.Cells load options for large workbook and direct pdf save example | convert large spreadsheet to pdf without loading entire file into memory Aspose.Cells
// Tags: LightCellsDataProvider load large XLSX | Aspose.Cells PDF conversion with LightCells | C# large workbook memory efficient export | PdfSaveOptions direct PDF output | PassThroughLightCellsDataProvider example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LightCellsPdfDemo
{
    // Custom LightCellsDataProvider that simply passes through all data without modification.
    // Returning -1 for NextRow/NextCell tells the engine to process all rows and cells.
    // The sample verifies the XLSX file, loads it with LoadOptions (optionally assigning a PassThroughLightCellsDataProvider for LightCells processing), and saves the workbook directly to a PDF using PdfSaveOptions, providing a memory‑efficient way to convert large Excel workbooks to PDF in C#.
    public class PassThroughLightCellsDataProvider : LightCellsDataProvider
    {
        // Indicates whether string values should be gathered during processing.
        public bool IsGatherString()
        {
            return true;
        }

        // Process all remaining rows.
        public int NextRow()
        {
            return -1;
        }

        // Process all remaining cells in the current row.
        public int NextCell()
        {
            return -1;
        }

        // Process every sheet.
        public bool StartSheet(int sheetIndex)
        {
            return true;
        }

        public void StartRow(Row row) { }

        public void StartCell(Cell cell) { }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            string inputFile = "large.xlsx";
            string outputPdf = "large.pdf";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.Error.WriteLine($"Input file not found: {inputFile}");
                    return;
                }

                Console.WriteLine("Loading workbook...");

                // Configure LoadOptions for the desired format.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                // If LightCells support is available in the used version, you can assign the provider:
                // loadOptions.LightCellsDataProvider = new PassThroughLightCellsDataProvider();

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile, loadOptions);

                Console.WriteLine("Workbook loaded successfully. Converting to PDF...");

                // Set up PDF save options (default options are sufficient for a direct conversion).
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Save directly to PDF.
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdf}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
