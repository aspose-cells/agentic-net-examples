using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfCompressionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["C2"].PutValue(0.5);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["C3"].PutValue(0.3);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(200);
                sheet.Cells["C4"].PutValue(0.8);

                // Configure PDF save options.
                // Note: In some versions of Aspose.Cells the Compression property may not be available.
                // If supported, you can set the compression level to maximum as shown below:
                // pdfOptions.Compression = PdfCompressionLevel.Maximum;
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                string outputPath = "CompressedOutput.pdf";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF file saved successfully at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}