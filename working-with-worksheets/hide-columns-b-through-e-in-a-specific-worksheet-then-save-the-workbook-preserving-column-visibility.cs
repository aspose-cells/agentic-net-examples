using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            using (Workbook workbook = new Workbook(inputPath))
            {
                // Choose the worksheet to modify.
                // Here we use the first worksheet; change the index or name as needed.
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide columns B (index 1) through E (index 4) inclusive.
                // Aspose.Cells uses zero‑based column indexes.
                for (int col = 1; col <= 4; col++)
                {
                    worksheet.Cells.HideColumn(col);
                }

                // Save the workbook. Hidden column states are preserved automatically.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with columns B‑E hidden.");
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}