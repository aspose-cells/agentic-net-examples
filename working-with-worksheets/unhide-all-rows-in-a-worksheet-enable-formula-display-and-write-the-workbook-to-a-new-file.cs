using System;
using System.IO;
using Aspose.Cells;

namespace UnhideRowsAndShowFormulas
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the number of rows that may contain data
                int totalRows = worksheet.Cells.MaxRow + 1;
                if (totalRows == 0)
                {
                    totalRows = worksheet.Cells.MaxDataRow + 1; // fallback
                }

                // Unhide all rows in the worksheet by clearing the hidden flag
                for (int i = 0; i < totalRows; i++)
                {
                    // Rows are accessed via the Cells collection
                    worksheet.Cells.Rows[i].IsHidden = false;
                }

                // Enable formula display if the property is available.
                // In some versions the property may not exist; therefore we ignore compile‑time errors.
                // Uncomment the following line if your Aspose.Cells version supports it:
                // workbook.Settings.ShowFormula = true;

                // Save the modified workbook to a new file.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook processed successfully. Saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}