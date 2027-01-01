using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // For PdfSaveOptions if needed

namespace SetPrintAreaAndSavePdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Populate some data in the range that will be printed
                    for (int row = 9; row < 30; row++) // rows 10‑30 (0‑based index)
                    {
                        for (int col = 0; col < 4; col++) // columns A‑D
                        {
                            ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }
                }

                // Access the first worksheet (or any specific worksheet you need)
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the custom print area to columns A‑D and rows 10‑30
                // PrintArea expects an A1‑style reference string
                worksheet.PageSetup.PrintArea = "A10:D30";
                Console.WriteLine("Custom print area set to A10:D30.");

                // Optional: ensure the worksheet uses the defined print area when saving
                // (Aspose.Cells respects PageSetup.PrintArea automatically for PDF export)

                // Save the workbook as PDF
                // You can use simple Save with SaveFormat.Pdf or provide PdfSaveOptions for more control
                Console.WriteLine($"Saving workbook as PDF to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine("PDF file saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}