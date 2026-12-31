using System;
using System.IO;
using Aspose.Cells;

namespace LoadWorkbookWithOptions
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file.
            string sourceFile = "input.xlsx";

            // Verify that the file exists before attempting to load.
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Error: The file \"{sourceFile}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Create LoadOptions. (LoadDataOnly is not available in this version,
                //    so we use default options which still load the workbook correctly.)
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Load the workbook using the configured LoadOptions.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(sourceFile, loadOptions);

                // -----------------------------------------------------------------
                // (Optional) Save the workbook to verify that it was loaded correctly.
                // -----------------------------------------------------------------
                string outputFile = "output.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Log any unexpected exceptions.
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}