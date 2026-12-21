// Title: Remove worksheets named "Temp" after loading an Excel workbook with Aspose.Cells in C#
// Common Searches: how to delete sheets named Temp after loading workbook using Aspose.Cells C# | Aspose.Cells C# remove specific worksheet after opening file | skip Temp worksheet when processing Excel file with Aspose.Cells .NET | filter out unwanted sheets after loading workbook in Aspose.Cells C# | programmatically delete Temp sheet from loaded workbook using Aspose.Cells
// Tags: Aspose.Cells remove worksheet by name C# | delete Temp sheet after workbook load | filter worksheets post load Aspose.Cells | exclude specific sheets during Excel processing .NET | Aspose.Cells workbook cleanup C#

using System;
using System.IO;
using Aspose.Cells;

namespace ExcludeSheetsDemo
{
    // The example loads an Excel file with Aspose.Cells, iterates through its worksheets in reverse order, removes any worksheet whose name equals "Temp" (case‑insensitive), lists the remaining sheet names, and saves the cleaned workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output_without_temp.xlsx";

            try
            {
                // Ensure the input file exists before attempting to load it.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook without any special load options.
                Workbook workbook = new Workbook(inputPath);

                // Remove all worksheets named "Temp".
                for (int i = workbook.Worksheets.Count - 1; i >= 0; i--)
                {
                    if (string.Equals(workbook.Worksheets[i].Name, "Temp", StringComparison.OrdinalIgnoreCase))
                    {
                        workbook.Worksheets.RemoveAt(i);
                    }
                }

                // Display the names of the remaining worksheets.
                Console.WriteLine("Worksheets present after excluding \"Temp\":");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Console.WriteLine("- " + ws.Name);
                }

                // Save the resulting workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any runtime errors.
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
