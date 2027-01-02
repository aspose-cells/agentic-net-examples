using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfWithITextSharp
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string excelPath = "input.xlsx";
            string pdfPath = "output.pdf";

            // Validate input file existence
            if (!File.Exists(excelPath))
            {
                Console.Error.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(excelPath))
                {
                    // Save the workbook directly as PDF
                    workbook.Save(pdfPath, SaveFormat.Pdf);
                }

                Console.WriteLine($"PDF successfully created at '{pdfPath}'.");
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