using System;
using System.IO;
using Aspose.Cells;

namespace TabIdZeroDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an existing workbook (optional). If not provided, a new workbook will be created.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            Workbook workbook = null;

            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with a few worksheets for demonstration.
                workbook = new Workbook();
                workbook.Worksheets[0].Name = "Sheet1";
                workbook.Worksheets.Add("Sheet2");
                workbook.Worksheets.Add("Sheet3");
                Console.WriteLine("Input file not found. Created a new workbook with three worksheets.");
            }

            // Iterate through all worksheets and attempt to set TabId to zero.
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet ws = workbook.Worksheets[i];
                try
                {
                    Console.WriteLine($"Attempting to set TabId = 0 for worksheet '{ws.Name}' (index {i}).");
                    ws.TabId = 0; // This is expected to throw an exception because zero is not a valid internal identifier.
                    Console.WriteLine($"[INFO] Successfully set TabId to 0 for worksheet '{ws.Name}'.");
                }
                catch (ArgumentException argEx)
                {
                    Console.WriteLine($"[EXPECTED] ArgumentException caught for worksheet '{ws.Name}': {argEx.Message}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[UNEXPECTED] Exception caught for worksheet '{ws.Name}': {ex.GetType().Name} - {ex.Message}");
                }
            }

            // Save the workbook to demonstrate that the file is still valid after the operations.
            string outputPath = "output.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}