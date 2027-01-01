using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Define file paths
        string csvPath = "sample.csv";
        string pdfPath = "output.pdf";

        // -----------------------------------------------------------------
        // Step 1: Create a sample CSV file that will be embedded as an attachment
        // -----------------------------------------------------------------
        CreateSampleCsv(csvPath);

        // -----------------------------------------------------------------
        // Step 2: Create a workbook and populate it with some data
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "Report";

        sheet.Cells["A1"].PutValue("Sales Report");
        sheet.Cells["A2"].PutValue("Generated on:");
        sheet.Cells["B2"].PutValue(DateTime.Now);
        sheet.Cells["A4"].PutValue("Product");
        sheet.Cells["B4"].PutValue("Quantity");
        sheet.Cells["C4"].PutValue("Price");

        sheet.Cells["A5"].PutValue("Apple");
        sheet.Cells["B5"].PutValue(10);
        sheet.Cells["C5"].PutValue(0.5);

        sheet.Cells["A6"].PutValue("Banana");
        sheet.Cells["B6"].PutValue(5);
        sheet.Cells["C6"].PutValue(0.3);

        sheet.Cells["A7"].PutValue("Orange");
        sheet.Cells["B7"].PutValue(8);
        sheet.Cells["C7"].PutValue(0.6);

        // -----------------------------------------------------------------
        // Step 3: Configure PDF save options
        // -----------------------------------------------------------------
        PdfSaveOptions pdfOptions = new PdfSaveOptions();

        // NOTE: Aspose.Cells PdfSaveOptions does not provide a direct API to embed
        // arbitrary file attachments into the generated PDF. If attachment functionality
        // is required, consider using Aspose.Pdf after the PDF is created.
        if (File.Exists(csvPath))
        {
            Console.WriteLine($"CSV file '{csvPath}' will be saved alongside the PDF (attachment not supported by PdfSaveOptions).");
        }
        else
        {
            Console.WriteLine($"Warning: CSV file not found at '{csvPath}'.");
        }

        // -----------------------------------------------------------------
        // Step 4: Save the workbook as a PDF using the configured options
        // -----------------------------------------------------------------
        try
        {
            workbook.Save(pdfPath, pdfOptions);
            Console.WriteLine($"PDF successfully saved to '{pdfPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving PDF: {ex.Message}");
        }
    }

    /// <summary>
    /// Generates a simple CSV file used for demonstration.
    /// </summary>
    /// <param name="path">The full path where the CSV file will be written.</param>
    private static void CreateSampleCsv(string path)
    {
        string[] csvLines =
        {
            "Id,Name,Quantity,Price",
            "1,Apple,10,0.5",
            "2,Banana,5,0.3",
            "3,Orange,8,0.6"
        };

        try
        {
            File.WriteAllLines(path, csvLines);
            Console.WriteLine($"Sample CSV created at '{path}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create CSV file: {ex.Message}");
        }
    }
}