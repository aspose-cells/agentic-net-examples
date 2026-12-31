using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath = "output.ods";

        if (args.Length > 0)
        {
            inputPath = args[0];
        }
        else
        {
            // Default input file (must exist in the working directory)
            inputPath = "input.xlsx";
        }

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        try
        {
            // Load the workbook from the input file
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // Demonstrate that formulas are present before saving to ODS
            // ------------------------------------------------------------
            Worksheet firstSheet = workbook.Worksheets[0];
            Cell sampleFormulaCell = firstSheet.Cells["C1"]; // Adjust as needed

            if (!string.IsNullOrEmpty(sampleFormulaCell.Formula))
            {
                Console.WriteLine($"Formula in C1 before saving: {sampleFormulaCell.Formula}");
            }
            else
            {
                Console.WriteLine("No formula detected in cell C1 before saving.");
            }

            // ------------------------------------------------------------
            // List existing named ranges to confirm they are present
            // ------------------------------------------------------------
            NameCollection namedRanges = workbook.Worksheets.Names;
            Console.WriteLine($"Number of named ranges in source workbook: {namedRanges.Count}");
            foreach (Name name in namedRanges)
            {
                Console.WriteLine($"  Name: {name.Text}, RefersTo: {name.RefersTo}");
            }

            // ------------------------------------------------------------
            // Save the workbook as an ODS file while preserving formulas
            // and named ranges (default behavior of Aspose.Cells)
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Ods);
            Console.WriteLine($"Workbook successfully saved as ODS to \"{outputPath}\".");

            // ------------------------------------------------------------
            // Load the saved ODS file to verify that formulas and named
            // ranges survived the conversion
            // ------------------------------------------------------------
            Workbook odsWorkbook = new Workbook(outputPath);
            Worksheet odsFirstSheet = odsWorkbook.Worksheets[0];
            Cell odsFormulaCell = odsFirstSheet.Cells["C1"];

            if (!string.IsNullOrEmpty(odsFormulaCell.Formula))
            {
                Console.WriteLine($"Formula in C1 after loading ODS: {odsFormulaCell.Formula}");
            }
            else
            {
                Console.WriteLine("Formula missing in cell C1 after loading ODS.");
            }

            NameCollection odsNamedRanges = odsWorkbook.Worksheets.Names;
            Console.WriteLine($"Number of named ranges in ODS workbook: {odsNamedRanges.Count}");
            foreach (Name name in odsNamedRanges)
            {
                Console.WriteLine($"  ODS Name: {name.Text}, RefersTo: {name.RefersTo}");
            }
        }
        catch (Exception ex)
        {
            // Output any unexpected errors without suppressing them
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}