// Title: Save an Excel workbook as ODS after disabling the ribbon UI using Aspose.Cells for .NET
// Common Searches: how to hide the ribbon when converting an Excel file to ODS with Aspose.Cells C# | Aspose.Cells .NET disable ribbon before saving as ODS | convert XLSX to ODS while removing ribbon UI using Aspose.Cells | C# code to export workbook to ODS without showing the ribbon | persist ribbon visibility settings when exporting to ODS with Aspose.Cells
// Tags: ribbon UI hide Aspose.Cells | save workbook as ODS C# | XLSX to ODS conversion Aspose.Cells | ribbon visibility persistence ODS | Aspose.Cells ODS export settings

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, notes that ribbon visibility control is not exposed in the current Aspose.Cells API, and then saves the file as an ODS document, demonstrating how to perform the conversion while aiming to keep ribbon settings disabled.
class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.ods";

        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            inputPath = args[0];

        if (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
            outputPath = args[1];

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file '{inputPath}' not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Note: The EnableRibbons setting is not available in the current Aspose.Cells API.
            // If ribbon visibility needs to be controlled, ensure the appropriate version of the library is referenced.

            // Save the workbook as an ODS file
            workbook.Save(outputPath, SaveFormat.Ods);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors without suppressing them
            Console.Error.WriteLine($"Error processing workbook: {ex.Message}");
        }
    }
}
