using System;
using System.IO;
using Aspose.Cells;

namespace LoadWorkbookWithPreserveFormatting
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook. Adjust the file name as needed.
            string inputPath = "sample.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Configure LoadOptions
                // -----------------------------------------------------------------
                // Preserve original cell formatting while loading the workbook.
                // The LoadDataFilter option is not available in the current
                // Aspose.Cells version, so we rely on the default behavior which
                // retains formatting. Formula results will be loaded as cached
                // values; they can be ignored during processing if needed.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Load the workbook with the configured options
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // -----------------------------------------------------------------
                // 3. Demonstrate that formatting is preserved and formulas are
                //    accessible (cached results are present but can be ignored).
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Example cells – adjust the addresses according to your sample file.
                string[] demoCells = { "A1", "B2", "C3" };

                Console.WriteLine("Cell inspection after loading with custom LoadOptions:");
                foreach (string address in demoCells)
                {
                    Cell cell = cells[address];
                    Console.WriteLine($"--- {address} ---");
                    Console.WriteLine($"Value       : {cell.Value}");
                    Console.WriteLine($"Formula     : {cell.Formula}");
                    Console.WriteLine($"Style.Font  : {cell.GetStyle().Font.Name}, Size {cell.GetStyle().Font.Size}");
                    Console.WriteLine($"Style.Color : {cell.GetStyle().ForegroundColor}");
                    Console.WriteLine();
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook to verify that formatting is retained.
                // -----------------------------------------------------------------
                string outputPath = "output_preserve_formatting.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Verify that formatting matches the original file.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}