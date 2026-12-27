using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // If three arguments are supplied: input file, output file, new FitToPagesWide value
            if (args.Length >= 3)
            {
                string inputPath = args[0];
                string outputPath = args[1];
                if (!int.TryParse(args[2], out int newFitValue))
                {
                    Console.WriteLine("The third argument must be an integer representing the new FitToPagesWide value.");
                    return;
                }

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                ProcessWorkbook(inputPath, outputPath, newFitValue);
            }
            else
            {
                // No arguments – create a demo workbook, modify FitToPagesWide and save it.
                Console.WriteLine("No command‑line arguments supplied. Running demo mode...");

                Workbook demoWorkbook = new Workbook();
                Worksheet demoSheet = demoWorkbook.Worksheets[0];
                demoSheet.Name = "DemoSheet";

                // Populate some sample data
                demoSheet.Cells["A1"].PutValue("Item");
                demoSheet.Cells["B1"].PutValue("Quantity");
                demoSheet.Cells["A2"].PutValue("Apple");
                demoSheet.Cells["B2"].PutValue(10);
                demoSheet.Cells["A3"].PutValue("Banana");
                demoSheet.Cells["B3"].PutValue(20);

                // Set an initial FitToPagesWide value
                demoSheet.PageSetup.FitToPagesWide = 1;
                Console.WriteLine($"Initial FitToPagesWide for sheet '{demoSheet.Name}': {demoSheet.PageSetup.FitToPagesWide}");

                // Change the value and log the change
                SetFitToPagesWide(demoSheet, 2);

                // Save the demo workbook
                string demoPath = "DemoFitToPagesWide.xlsx";
                demoWorkbook.Save(demoPath);
                Console.WriteLine($"Demo workbook saved to: {demoPath}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    /// <summary>
    /// Loads a workbook, updates FitToPagesWide for every worksheet, logs changes, and saves the result.
    /// </summary>
    static void ProcessWorkbook(string inputPath, string outputPath, int newFitValue)
    {
        Workbook workbook = new Workbook(inputPath);
        foreach (Worksheet ws in workbook.Worksheets)
        {
            SetFitToPagesWide(ws, newFitValue);
        }

        workbook.Save(outputPath);
        Console.WriteLine($"Processed workbook saved to: {outputPath}");
    }

    /// <summary>
    /// Logs the original FitToPagesWide value, updates it if different, and logs the new value.
    /// </summary>
    static void SetFitToPagesWide(Worksheet worksheet, int newValue)
    {
        // FitToPagesWide is part of the PageSetup class.
        int originalValue = worksheet.PageSetup.FitToPagesWide;

        if (originalValue != newValue)
        {
            Console.WriteLine($"Worksheet '{worksheet.Name}': FitToPagesWide changing from {originalValue} to {newValue}.");
            worksheet.PageSetup.FitToPagesWide = newValue;
            Console.WriteLine($"Worksheet '{worksheet.Name}': FitToPagesWide is now {worksheet.PageSetup.FitToPagesWide}.");
        }
        else
        {
            Console.WriteLine($"Worksheet '{worksheet.Name}': FitToPagesWide already set to {originalValue}; no change needed.");
        }
    }
}