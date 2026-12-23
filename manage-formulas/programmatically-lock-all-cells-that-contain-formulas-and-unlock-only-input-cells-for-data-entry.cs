using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the workbook. If a path is supplied as a command‑line argument, use it;
        // otherwise create a sample workbook in the current directory.
        string workbookPath;
        if (args.Length > 0 && File.Exists(args[0]))
        {
            workbookPath = args[0];
            Console.WriteLine($"Loading workbook from \"{workbookPath}\"");
        }
        else
        {
            workbookPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleInput.xlsx");
            Console.WriteLine($"No valid input file supplied. Creating a sample workbook at \"{workbookPath}\"");
            CreateSampleWorkbook(workbookPath);
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(workbookPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Process each worksheet
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Console.WriteLine($"Processing worksheet: {sheet.Name}");

            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            // Iterate through all used cells
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];

                    // Determine if the cell contains a formula
                    bool hasFormula = !string.IsNullOrEmpty(cell.Formula);

                    // Retrieve the current style, modify the lock flag, and re‑apply it
                    Style style = cell.GetStyle();
                    style.IsLocked = hasFormula; // lock if formula, unlock otherwise
                    cell.SetStyle(style);
                }
            }

            // Protect the worksheet so that the lock settings take effect
            // Using a simple password; you can change or omit it as needed.
            sheet.Protect(ProtectionType.All, "password", null);
            Console.WriteLine($"Worksheet \"{sheet.Name}\" protected.");
        }

        // Save the modified workbook
        string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "LockedFormulas.xlsx");
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Creates a simple workbook with some data and formulas for demonstration purposes.
    /// </summary>
    private static void CreateSampleWorkbook(string path)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells c = ws.Cells;

        // Header
        c["A1"].PutValue("Item");
        c["B1"].PutValue("Quantity");
        c["C1"].PutValue("Unit Price");
        c["D1"].PutValue("Total");

        // Sample rows
        c["A2"].PutValue("Apple");
        c["B2"].PutValue(10);
        c["C2"].PutValue(0.5);
        c["D2"].Formula = "=B2*C2";

        c["A3"].PutValue("Banana");
        c["B3"].PutValue(5);
        c["C3"].PutValue(0.8);
        c["D3"].Formula = "=B3*C3";

        // Grand total (formula)
        c["C4"].PutValue("Grand Total");
        c["D4"].Formula = "=SUM(D2:D3)";

        // Save the sample file
        wb.Save(path, SaveFormat.Xlsx);
    }
}