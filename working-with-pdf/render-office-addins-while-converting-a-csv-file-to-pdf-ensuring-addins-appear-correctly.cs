using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace CsvToPdfWithAddIns
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: CsvToPdfWithAddIns.exe <inputCsvPath> <outputPdfPath>
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: CsvToPdfWithAddIns.exe <inputCsvPath> <outputPdfPath>");
                return;
            }

            string csvPath = args[0];
            string pdfPath = args[1];

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load CSV data into a Workbook
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvPath, loadOptions);

                // ------------------------------------------------------------
                // 2. Simulate an Office Add‑In (add a simple button shape)
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangular shape (button) at the top‑right corner.
                // Parameters: type, upper left row, upper left column, row offset, column offset, width, height
                Shape shape = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,
                    0,    // upper left row
                    5,    // upper left column
                    0,    // upper left row offset
                    0,    // upper left column offset
                    150,  // width
                    30);  // height

                shape.Name = "AddInButton";
                shape.Text = "My Add‑In";
                shape.Placement = PlacementType.FreeFloating;
                shape.Line.Weight = 1.0; // line thickness
                // Optional visual styling (commented out if not supported by the used version)
                // shape.Line.Color = System.Drawing.Color.DarkBlue;
                // shape.Fill.Color = System.Drawing.Color.LightGray;

                // ------------------------------------------------------------
                // 3. Configure PDF save options
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render each worksheet on a separate page for clarity.
                    OnePagePerSheet = true
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF
                // ------------------------------------------------------------
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"CSV file '{csvPath}' successfully converted to PDF with add‑ins at '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}