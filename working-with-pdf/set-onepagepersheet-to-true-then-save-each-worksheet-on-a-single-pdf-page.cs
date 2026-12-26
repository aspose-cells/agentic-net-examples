using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsOnePagePerSheetPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            // Ensure the input workbook exists; if not, create a sample workbook with multiple worksheets
            if (!File.Exists(inputFile))
            {
                CreateSampleWorkbook(inputFile);
                Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputFile)}'.");
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook '{inputFile}' loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Display worksheet names (for verification)
            Console.WriteLine("Worksheets in the workbook:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"- {ws.Name}");
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // OnePagePerSheet forces the entire content of each sheet onto a single PDF page
                OnePagePerSheet = true,

                // Optional: set PDF/A compliance (can be omitted if not required)
                Compliance = PdfCompliance.PdfA1b
            };

            // Save the workbook as a PDF. With OnePagePerSheet = true,
            // each worksheet will occupy exactly one page in the resulting PDF.
            try
            {
                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"PDF saved successfully to '{Path.GetFullPath(outputFile)}'.");
                Console.WriteLine("Each worksheet is rendered on a single PDF page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook with three worksheets and populates them with data.
        /// This method is used only when the expected input file does not exist.
        /// </summary>
        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();

            // Worksheet 1
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Sales";
            ws1.Cells["A1"].PutValue("Product");
            ws1.Cells["B1"].PutValue("Quantity");
            ws1.Cells["C1"].PutValue("Price");
            ws1.Cells["A2"].PutValue("Apple");
            ws1.Cells["B2"].PutValue(120);
            ws1.Cells["C2"].PutValue(0.5);
            ws1.Cells["A3"].PutValue("Banana");
            ws1.Cells["B3"].PutValue(80);
            ws1.Cells["C3"].PutValue(0.3);
            ws1.Cells["D2"].Formula = "=B2*C2";
            ws1.Cells["D3"].Formula = "=B3*C3";
            ws1.Cells["D4"].Formula = "=SUM(D2:D3)";
            ws1.Cells["D4"].PutValue("Total");

            // Worksheet 2
            Worksheet ws2 = wb.Worksheets.Add("Employees");
            ws2.Cells["A1"].PutValue("ID");
            ws2.Cells["B1"].PutValue("Name");
            ws2.Cells["C1"].PutValue("Department");
            ws2.Cells["A2"].PutValue(101);
            ws2.Cells["B2"].PutValue("John Doe");
            ws2.Cells["C2"].PutValue("Finance");
            ws2.Cells["A3"].PutValue(102);
            ws2.Cells["B3"].PutValue("Jane Smith");
            ws2.Cells["C3"].PutValue("HR");

            // Worksheet 3
            Worksheet ws3 = wb.Worksheets.Add("Summary");
            ws3.Cells["A1"].PutValue("Report generated on:");
            ws3.Cells["B1"].PutValue(DateTime.Now);
            ws3.Cells["A2"].PutValue("Total worksheets:");
            ws3.Cells["B2"].PutValue(wb.Worksheets.Count);

            // Save the sample workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}