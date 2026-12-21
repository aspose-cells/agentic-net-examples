// Title: C# Convert a TSV file to a comma‑separated CSV using Aspose.Cells LoadFormat.Tsv and TxtSaveOptions
// Common Searches: asp.net core load tsv file with Aspose.Cells and save as csv | c# Aspose.Cells convert tab delimited file to comma delimited csv | how to set separator when saving workbook as csv using Aspose.Cells | using TxtLoadOptions LoadFormat.Tsv to read tsv in C# | command line arguments for tsv to csv conversion with Aspose.Cells
// Tags: Aspose.Cells TxtLoadOptions LoadFormat.Tsv | Aspose.Cells TxtSaveOptions CSV separator | TSV to CSV conversion C# Aspose.Cells | load tab‑delimited file Aspose.Cells | save workbook as comma‑separated CSV Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example demonstrates loading a tab‑separated values (TSV) file with Aspose.Cells TxtLoadOptions configured for LoadFormat.Tsv, creating a Workbook, and then exporting it to a comma‑separated CSV file by setting TxtSaveOptions to use a comma separator. It supports optional command‑line paths and includes basic error handling.
class Program
{
    static void Main(string[] args)
    {
        // Define input TSV and output CSV file paths.
        // You can modify these paths or pass them as command‑line arguments.
        string inputTsvPath = "input.tsv";
        string outputCsvPath = "output.csv";

        // If arguments are provided, use them.
        if (args.Length >= 2)
        {
            inputTsvPath = args[0];
            outputCsvPath = args[1];
        }

        try
        {
            // Verify that the input file exists.
            if (!File.Exists(inputTsvPath))
                throw new FileNotFoundException($"Input TSV file not found: {inputTsvPath}");

            // Load the TSV file.
            // TxtLoadOptions allows us to specify the exact format (TSV) and the tab separator.
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Tsv)
            {
                // Explicitly set the separator to tab for clarity.
                Separator = '\t',
                SeparatorString = "\t",
                // Keep default parsing behavior.
                HasTextQualifier = true,
                TextQualifier = '\"',
                HasFormula = false
            };

            // Create a workbook from the TSV file using the load options.
            Workbook workbook = new Workbook(inputTsvPath, loadOptions);

            // Prepare save options for CSV output.
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                // Use comma as the separator for CSV.
                Separator = ',',
                SeparatorString = ",",
                // Optional: do not quote all fields unless necessary.
                AlwaysQuoted = false,
                // Export only the active sheet (default behavior).
                ExportAllSheets = false
            };

            // Save the workbook as a CSV file.
            workbook.Save(outputCsvPath, saveOptions);

            Console.WriteLine($"Successfully converted '{inputTsvPath}' to '{outputCsvPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during conversion:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
