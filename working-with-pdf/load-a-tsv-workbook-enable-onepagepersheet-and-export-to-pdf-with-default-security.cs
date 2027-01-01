using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputTsvPath = "sample.tsv";
        string outputPdfPath = "result.pdf";

        // Ensure the input TSV file exists; if not, create a simple one for demonstration
        if (!File.Exists(inputTsvPath))
        {
            try
            {
                string[] tsvLines =
                {
                    "Name\tAge\tCountry",
                    "Alice\t30\tUSA",
                    "Bob\t25\tCanada",
                    "Charlie\t35\tUK"
                };
                File.WriteAllLines(inputTsvPath, tsvLines);
                Console.WriteLine($"Created sample TSV file at '{Path.GetFullPath(inputTsvPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample TSV file: {ex.Message}");
                Environment.Exit(1);
            }
        }

        // Load the TSV workbook using TxtLoadOptions with tab separator
        Workbook workbook;
        try
        {
            TxtLoadOptions loadOptions = new TxtLoadOptions
            {
                Separator = '\t' // Correct property for specifying the delimiter
            };

            workbook = new Workbook(inputTsvPath, loadOptions);
            Console.WriteLine("TSV workbook loaded successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error loading TSV workbook: {ex.Message}");
            Environment.Exit(1);
            return; // Unreachable, but required for compiler flow analysis
        }

        // Configure PDF save options with OnePagePerSheet enabled (default security)
        PdfSaveOptions pdfOptions = new PdfSaveOptions
        {
            OnePagePerSheet = true
        };

        // Save the workbook to PDF
        try
        {
            workbook.Save(outputPdfPath, pdfOptions);
            Console.WriteLine($"Workbook exported to PDF successfully at '{Path.GetFullPath(outputPdfPath)}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error saving PDF: {ex.Message}");
            Environment.Exit(1);
        }
    }
}