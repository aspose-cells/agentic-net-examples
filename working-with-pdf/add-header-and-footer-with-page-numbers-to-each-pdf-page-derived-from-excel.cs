using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Paths for input Excel file and output PDF file
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                // Populate some data to generate multiple pages when printed
                ws.Cells["A1"].PutValue("Header/Footer with Page Numbers Demo");
                for (int row = 2; row <= 200; row++)
                {
                    ws.Cells[row - 1, 0].PutValue($"Row {row - 1}");
                    ws.Cells[row - 1, 1].PutValue($"Data {row - 1}");
                }
            }

            // Apply header and footer with page numbers to every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Header sections: left (0), center (1), right (2)
                sheet.PageSetup.SetHeader(0, ""); // left empty
                sheet.PageSetup.SetHeader(1, "&\"Arial,Bold\"&12 Sample Report"); // centered title
                sheet.PageSetup.SetHeader(2, "&D"); // right side shows current date

                // Footer sections: left (0), center (1), right (2)
                sheet.PageSetup.SetFooter(0, ""); // left empty
                sheet.PageSetup.SetFooter(1, "Page &P of &N"); // centered page number
                sheet.PageSetup.SetFooter(2, ""); // right empty

                // No explicit PrintHeaders/PrintFooters properties are required; headers/footers are printed by default.
            }

            // Configure PDF save options (optional customizations)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Keep the original pagination; set to true if you want each sheet on a single page
                OnePagePerSheet = false,
                // Example compliance setting; remove or change as needed
                Compliance = PdfCompliance.PdfA1b
            };

            // Save the workbook as PDF
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}