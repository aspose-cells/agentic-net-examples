using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        string inputPath = "input.xlsx";
        string outputPdfPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file '{inputPath}' does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified Excel file
            Workbook workbook = new Workbook(inputPath);

            // Work with the first worksheet (adjust index if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Unhide rows 30 to 35 (zero‑based index: rows 29‑34)
            for (int rowIndex = 29; rowIndex <= 34; rowIndex++)
            {
                // Ensure the row exists; accessing a cell forces row creation if needed
                if (worksheet.Cells[rowIndex, 0].Value == null)
                {
                    worksheet.Cells[rowIndex, 0].PutValue(string.Empty);
                }

                Row row = worksheet.Cells.Rows[rowIndex];
                if (row != null)
                {
                    row.IsHidden = false;
                    // Optionally auto‑fit the row to restore its default height
                    worksheet.AutoFitRow(rowIndex);
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPdfPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as PDF
            workbook.Save(outputPdfPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully unhid rows 30‑35 and saved PDF to '{outputPdfPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}