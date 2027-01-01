using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Paths for input and output files
        string inputPath = "ConditionalFormattingDemo.xlsx";
        string outputPdfPath = "ConditionalFormattingDemo.pdf";

        try
        {
            // -------------------------------------------------------------
            // 1. Load existing workbook or create a sample one if it doesn't exist
            // -------------------------------------------------------------
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded existing workbook: {inputPath}");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data in column A (values 1..10)
                for (int i = 0; i < 10; i++)
                {
                    sheet.Cells[i, 0].PutValue(i + 1);
                }

                // Save the sample workbook for later inspection
                workbook.Save(inputPath);
                Console.WriteLine($"Created sample workbook: {inputPath}");
            }

            // -------------------------------------------------------------
            // 2. Apply conditional formatting: highlight cells > 5 with red fill
            // -------------------------------------------------------------
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the range to which the conditional formatting will be applied
            CellArea range = CellArea.CreateCellArea("A1", "A10");

            // Add a new ConditionalFormatting entry
            int cfIndex = worksheet.ConditionalFormattings.Add();
            var cf = worksheet.ConditionalFormattings[cfIndex];
            cf.AddArea(range);

            // Create a condition: Cell value greater than 5
            int conditionIndex = cf.AddCondition(FormatConditionType.CellValue, OperatorType.GreaterThan, "5", null);

            // Set the style for the condition (red background, white font)
            var style = cf[conditionIndex].Style;
            style.BackgroundColor = Color.Red;
            style.Font.Color = Color.White;

            Console.WriteLine("Conditional formatting applied: cells > 5 will appear with red background.");

            // -------------------------------------------------------------
            // 3. Save the workbook as PDF, ensuring conditional formatting is rendered
            // -------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = true
            };

            // Save directly to PDF using the options; format is inferred from the file extension
            workbook.Save(outputPdfPath, pdfOptions);
            Console.WriteLine($"Workbook successfully converted to PDF: {outputPdfPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}