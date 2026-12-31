using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for input and output files
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Name of the worksheet we want to work with
        string targetSheetName = "DataSheet";

        Workbook workbook = null;

        try
        {
            // Load an existing workbook if it exists; otherwise create a demo workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a demo workbook.");
                workbook = new Workbook();
                Worksheet demoSheet = workbook.Worksheets[0];
                demoSheet.Name = targetSheetName;

                // Add some formulas for demonstration
                demoSheet.Cells["A1"].Formula = "=SUM(1,2,3)";
                demoSheet.Cells["A2"].Formula = "=A1*2";
                workbook.CalculateFormula();

                Console.WriteLine("Demo workbook created with formulas in A1 and A2.");
            }

            // Retrieve the worksheet by its name (case‑insensitive)
            Worksheet targetSheet = null;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (string.Equals(ws.Name, targetSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    targetSheet = ws;
                    break;
                }
            }

            if (targetSheet == null)
            {
                Console.WriteLine($"Worksheet \"{targetSheetName}\" not found. Available worksheets:");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Console.WriteLine($"- {ws.Name}");
                }
                return;
            }

            // Instruct the worksheet to show formulas instead of calculated values
            targetSheet.ShowFormulas = true;
            Console.WriteLine($"ShowFormulas set to true for worksheet \"{targetSheet.Name}\".");

            // Demonstrate the effect by printing the string representation of a couple of cells
            Console.WriteLine($"Cell A1 displays: {targetSheet.Cells["A1"].StringValue}");
            Console.WriteLine($"Cell A2 displays: {targetSheet.Cells["A2"].StringValue}");

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}