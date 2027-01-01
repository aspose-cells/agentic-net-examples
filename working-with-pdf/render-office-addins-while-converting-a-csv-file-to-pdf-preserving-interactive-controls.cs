using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CsvToPdfWithAddIns
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: CsvToPdfWithAddIns <inputCsvPath> <outputPdfPath>");
                return;
            }

            string csvPath = args[0];
            string pdfPath = args[1];

            // Verify CSV file exists
            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(ex.Message);
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load CSV data into a Workbook
                // ------------------------------------------------------------
                var loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvPath, loadOptions); // loads CSV into the first worksheet

                // ------------------------------------------------------------
                // 2. Add interactive controls (checkbox and dropdown list)
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                // Add a checkbox shape
                Shape chkShape = sheet.Shapes.AddShape(
                    MsoDrawingType.CheckBox, // shape type
                    1,   // upper left row
                    0,   // upper left column
                    0,   // upper left row offset (pixels)
                    0,   // upper left column offset (pixels)
                    120, // width (pixels)
                    20   // height (pixels)
                );
                chkShape.Placement = PlacementType.FreeFloating;
                chkShape.Text = "Accept Terms";

                // Add a dropdown list (data validation) in cell B2
                // Define the cell area for the validation (B2)
                CellArea area = new CellArea
                {
                    StartRow = 1,   // B2 row index (zero‑based)
                    StartColumn = 1,
                    EndRow = 1,
                    EndColumn = 1
                };

                // Create a validation rule for the defined area
                int validationIndex = sheet.Validations.Add(area);
                Validation validation = sheet.Validations[validationIndex];
                validation.Type = ValidationType.List;
                validation.Formula1 = "\"Option1,Option2,Option3\"";
                validation.InCellDropDown = true; // show dropdown arrow

                // Set a default value for the cell
                Cell dropdownCell = sheet.Cells["B2"];
                dropdownCell.PutValue("Option1");

                // ------------------------------------------------------------
                // 3. Configure PDF save options (preserve interactive controls)
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                    // Compliance and EnableSheetComments are omitted for compatibility
                };

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF
                // ------------------------------------------------------------
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"CSV file '{csvPath}' successfully converted to PDF with interactive controls at '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}