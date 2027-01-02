using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden by command‑line arguments
        string inputFile = "input.xlsx";
        string outputFile = "output.xlsx";

        if (args.Length > 0)
            inputFile = args[0];
        if (args.Length > 1)
            outputFile = args[1];

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputFile))
        {
            Console.Error.WriteLine($"Input file \"{inputFile}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);

            // Ensure all formulas are evaluated before inspection
            workbook.CalculateFormula();

            // Iterate through every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Iterate through all cells that contain data
                foreach (Cell cell in cells)
                {
                    // Process only cells that have a formula and resulted in an error
                    if (cell.IsFormula && cell.IsErrorValue)
                    {
                        // Check if the evaluated value is a DIV/0! error
                        if (cell.StringValue == "#DIV/0!")
                        {
                            Console.WriteLine($"Replacing DIV/0! error at {sheet.Name}!{cell.Name} with 0");
                            cell.PutValue(0);
                        }
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputFile);
            Console.WriteLine($"Processing complete. Saved workbook to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}