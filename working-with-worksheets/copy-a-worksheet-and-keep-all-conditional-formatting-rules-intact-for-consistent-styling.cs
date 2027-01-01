using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string sheetNameToCopy = "Sheet1";
        string outputPath = "output.xlsx";

        if (args.Length > 0) inputPath = args[0];
        if (args.Length > 1) sheetNameToCopy = args[1];
        if (args.Length > 2) outputPath = args[2];

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the source workbook
            Workbook workbook = new Workbook(inputPath);
            WorksheetCollection worksheets = workbook.Worksheets;

            // Locate the worksheet that should be copied
            Worksheet sourceSheet;
            try
            {
                sourceSheet = worksheets[sheetNameToCopy];
            }
            catch (ArgumentException)
            {
                Console.WriteLine($"Error: Worksheet \"{sheetNameToCopy}\" not found in \"{inputPath}\".");
                return;
            }

            // Perform the copy – this copies all data, formatting, charts, and conditional formatting
            int copiedIndex = worksheets.AddCopy(sheetNameToCopy);
            Worksheet copiedSheet = worksheets[copiedIndex];
            copiedSheet.Name = sheetNameToCopy + "_Copy";

            // Inform the user that the copy was successful
            Console.WriteLine($"Worksheet \"{sheetNameToCopy}\" was copied to \"{copiedSheet.Name}\".");

            // Save the workbook with the new copy
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}