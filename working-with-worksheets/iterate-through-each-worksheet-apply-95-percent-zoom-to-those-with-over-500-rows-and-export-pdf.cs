using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath = "output.pdf";

        if (args.Length >= 1)
        {
            inputPath = args[0];
        }
        else
        {
            Console.WriteLine("Please provide the path to the input Excel file as the first argument.");
            return;
        }

        if (args.Length >= 2)
        {
            outputPath = args[1];
        }

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the number of rows that actually contain data
                // MaxDataRow is zero‑based; add 1 to get a count
                int usedRows = sheet.Cells.MaxDataRow + 1;

                if (usedRows > 500)
                {
                    // Apply 95% zoom
                    sheet.Zoom = 95;
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" has {usedRows} rows. Zoom set to 95%.");
                }
                else
                {
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" has {usedRows} rows. No zoom change.");
                }
            }

            // Prepare PDF save options (default options are sufficient for this task)
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Save the workbook as PDF
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}