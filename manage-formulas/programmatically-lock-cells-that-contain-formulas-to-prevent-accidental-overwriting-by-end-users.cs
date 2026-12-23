using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }
            }
            else
            {
                // No arguments supplied – create a demo workbook with formulas
                inputPath = null;
                outputPath = "LockedFormulasDemo.xlsx";
                CreateDemoWorkbook(outputPath);
                Console.WriteLine($"Demo workbook created at \"{outputPath}\". It will now be processed to lock formula cells.");
                // Reload the just‑created workbook for processing
                inputPath = outputPath;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            // We'll work on the first worksheet (adjust as needed)
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Iterate through all used cells
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    // Determine if the cell contains a formula
                    bool hasFormula = !string.IsNullOrEmpty(cell.Formula);

                    // Retrieve current style, modify the Locked flag, and re‑apply
                    Style style = cell.GetStyle();
                    style.IsLocked = hasFormula; // lock only if it has a formula
                    cell.SetStyle(style);
                }
            }

            // Protect the worksheet – only the Contents protection type is needed
            // (you may add a password if desired)
            sheet.Protect(ProtectionType.Contents);

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with formula cells locked at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Creates a simple workbook containing some data and formulas.
    /// This helper is used when the user does not supply an input file.
    /// </summary>
    private static void CreateDemoWorkbook(string filePath)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells c = ws.Cells;

        // Header
        c["A1"].PutValue("Item");
        c["B1"].PutValue("Price");

        // Data rows
        c["A2"].PutValue("Apple");
        c["B2"].PutValue(2.5);
        c["A3"].PutValue("Orange");
        c["B3"].PutValue(1.8);

        // Formula row
        c["A4"].PutValue("Total:");
        c["B4"].Formula = "=SUM(B2:B3)";

        // Calculate formulas so the result is stored
        wb.CalculateFormula();

        wb.Save(filePath);
    }
}