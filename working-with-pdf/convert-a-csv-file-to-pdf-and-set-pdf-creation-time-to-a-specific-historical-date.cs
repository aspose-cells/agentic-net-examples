// Title: Convert CSV to PDF and set a custom creation timestamp with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set PDF CreatedTime when converting CSV to PDF | How to assign a historical creation date to a PDF generated from CSV using Aspose.Cells | Aspose.Cells PdfSaveOptions example for custom PDF metadata in .NET | Saving CSV as PDF with Aspose.Cells while specifying output folder path | Enable PDF/A-1b compliance when exporting CSV to PDF with Aspose.Cells
// Tags: Aspose.Cells CSV to PDF conversion | PdfSaveOptions custom metadata | PDF creation timestamp Aspose.Cells | PDF/A-1b export option Aspose.Cells | output directory handling C# Aspose.Cells | LoadOptions CSV format Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads a CSV file into an Aspose.Cells Workbook using LoadOptions, defines a historic DateTime, ensures the target folder exists, configures PdfSaveOptions with the CreatedTime property (and optionally PDF/A‑1b compliance), and saves the workbook as a PDF while reporting success or errors.
class Program
{
    static void Main()
    {
        // Paths for input CSV and output PDF
        string csvPath = "input.csv";
        string pdfPath = "output.pdf";

        // Verify that the CSV file exists
        if (!File.Exists(csvPath))
        {
            Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
            return;
        }

        // Load the CSV file into a Workbook
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
        Workbook workbook;
        try
        {
            workbook = new Workbook(csvPath, loadOptions);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading CSV file: {ex.Message}");
            return;
        }

        // Define the historical creation date for the PDF
        DateTime historicalCreationTime = new DateTime(1995, 5, 23, 10, 30, 0);

        // Ensure the output directory exists
        try
        {
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(pdfPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating output directory: {ex.Message}");
            return;
        }

        // Configure PDF save options
        PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
        {
            // Set the creation time that will be written into the PDF metadata
            CreatedTime = historicalCreationTime,

            // Optional: set compliance to PDF/A-1b for better archival
            // Compliance = PdfCompliance.PdfA1b
        };

        // Save the workbook as a PDF using the configured options
        try
        {
            workbook.Save(pdfPath, pdfSaveOptions);
            Console.WriteLine($"Successfully converted '{csvPath}' to PDF.");
            Console.WriteLine($"PDF creation time set to: {historicalCreationTime:u}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving PDF file: {ex.Message}");
        }
    }
}
