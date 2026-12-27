using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFilterObjectsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            string inputFile = "input.xlsx";
            string outputFile = "output_filtered.xlsx";

            try
            {
                // Verify that the input file exists before attempting to load it.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found.");
                    return;
                }

                // -----------------------------------------------------------------
                // 1. Configure LoadOptions.
                // -----------------------------------------------------------------
                // LoadOptions allows us to specify which parts of the workbook
                // should be loaded. In this example we load the workbook with the
                // default options (all objects). If a newer Aspose.Cells version
                // supports filtering out data validation via LoadFilter, the
                // corresponding code can be added here.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Load the workbook with the configured options.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputFile, loadOptions);

                // -----------------------------------------------------------------
                // 3. Simple data extraction – read the first few rows of the first sheet.
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                Console.WriteLine("Extracted data (first 5 rows, columns A‑C):");
                for (int row = 0; row < 5; row++)
                {
                    string colA = cells[row, 0].StringValue;
                    string colB = cells[row, 1].StringValue;
                    string colC = cells[row, 2].StringValue;
                    Console.WriteLine($"Row {row + 1}: A=\"{colA}\", B=\"{colB}\", C=\"{colC}\"");
                }

                // -----------------------------------------------------------------
                // 4. (Optional) Save the workbook to verify that it can still be written.
                // -----------------------------------------------------------------
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Report any exception with full details.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}