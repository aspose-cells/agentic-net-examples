// Title: Update Excel workbook built‑in and custom document properties and export the active sheet to CSV with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set workbook Author and Title properties before saving as CSV | How to add a custom document property to an Excel file using Aspose.Cells .NET | Export only the active worksheet to a UTF‑8 CSV with Aspose.Cells TxtSaveOptions | Programmatically modify Excel metadata and generate CSV output in C# | Aspose.Cells example updating built‑in properties and converting to CSV via command line
// Tags: update built‑in document properties Aspose.Cells | add custom workbook property Aspose.Cells | export active worksheet to CSV Aspose.Cells | TxtSaveOptions CSV configuration Aspose.Cells | UTF‑8 CSV output Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The example loads an Excel workbook, updates built‑in properties such as Author, Title, and Comments, adds or updates a custom property named "ProcessedBy", configures TxtSaveOptions for CSV with a comma separator and UTF‑8 encoding, and saves only the active worksheet as a CSV file to a user‑specified path, handling missing files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output CSV path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputCsvPath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Validate input file existence
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------
            // Update built‑in document properties
            // ------------------------------
            // Author
            if (workbook.BuiltInDocumentProperties.Contains("Author"))
                workbook.BuiltInDocumentProperties["Author"].Value = "Automated Process";

            // Title
            if (workbook.BuiltInDocumentProperties.Contains("Title"))
                workbook.BuiltInDocumentProperties["Title"].Value = "Processed Workbook";

            // Comments (optional)
            if (workbook.BuiltInDocumentProperties.Contains("Comments"))
                workbook.BuiltInDocumentProperties["Comments"].Value = $"Properties updated on {DateTime.UtcNow:u}";

            // ------------------------------
            // Add or update a custom document property
            // ------------------------------
            const string customPropName = "ProcessedBy";
            if (workbook.CustomDocumentProperties.Contains(customPropName))
                workbook.CustomDocumentProperties[customPropName].Value = "Aspose.Cells Example";
            else
                workbook.CustomDocumentProperties.Add(customPropName, "Aspose.Cells Example");

            // ------------------------------
            // Export the active worksheet to CSV
            // ------------------------------
            // Configure CSV (text) save options
            TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                Separator = ',',               // Use comma as delimiter
                ExportAllSheets = false,       // Export only the active sheet (default behavior)
                Encoding = Encoding.UTF8       // Ensure UTF‑8 encoding for downstream processing
            };

            // Save the workbook as CSV
            workbook.Save(outputPath, csvOptions);

            Console.WriteLine($"Successfully processed \"{Path.GetFileName(inputPath)}\" and saved CSV to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
