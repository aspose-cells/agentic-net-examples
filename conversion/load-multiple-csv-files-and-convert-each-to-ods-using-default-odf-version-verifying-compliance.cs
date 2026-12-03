// Title: Convert multiple CSV files to ODS in C# with Aspose.Cells using the default ODF version and verify each output
// Common Searches: C# code to convert all CSV files in a directory to ODS with Aspose.Cells | how to verify ODS file validity after saving with Aspose.Cells .NET | batch processing CSV to ODS using default ODF version in Aspose.Cells | load CSV using LoadOptions LoadFormat.Csv and save as ODS in C# | Aspose.Cells example for converting multiple CSVs to OpenDocument Spreadsheet
// Tags: batch CSV to ODS conversion Aspose.Cells C# | LoadOptions LoadFormat.Csv usage | OdsSaveOptions default ODF version | ODS file validation after save Aspose.Cells | process multiple files in folder C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Ods;

// The sample scans a given folder for *.csv files, loads each file into an Aspose.Cells Workbook with LoadOptions set to LoadFormat.Csv, saves it as an ODS document using default OdsSaveOptions (default ODF version), then reloads the ODS to confirm it is valid, reporting success or errors for every file.
class Program
{
    static void Main(string[] args)
    {
        // Determine the folder containing CSV files.
        // If a folder path is supplied as the first argument, use it; otherwise use the current directory.
        string csvFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

        if (!Directory.Exists(csvFolder))
        {
            Console.WriteLine($"Error: The folder \"{csvFolder}\" does not exist.");
            return;
        }

        // Get all *.csv files in the folder (non‑recursive).
        string[] csvFiles = Directory.GetFiles(csvFolder, "*.csv", SearchOption.TopDirectoryOnly);

        if (csvFiles.Length == 0)
        {
            Console.WriteLine($"No CSV files found in \"{csvFolder}\".");
            return;
        }

        Console.WriteLine($"Found {csvFiles.Length} CSV file(s) in \"{csvFolder}\".");
        Console.WriteLine();

        foreach (string csvPath in csvFiles)
        {
            try
            {
                Console.WriteLine($"Processing \"{Path.GetFileName(csvPath)}\"...");

                // Load the CSV file into a Workbook.
                // LoadOptions with LoadFormat.Csv tells Aspose.Cells to treat the source as CSV.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvPath, loadOptions);

                // Prepare ODS save options – we use the defaults, which correspond to the default ODF version.
                OdsSaveOptions odsOptions = new OdsSaveOptions();

                // Determine the output ODS file path (same name, .ods extension, placed beside the source CSV).
                string odsPath = Path.ChangeExtension(csvPath, ".ods");

                // Save the workbook as ODS using the prepared options.
                workbook.Save(odsPath, odsOptions);

                // Verify compliance by attempting to load the generated ODS file.
                // If the file is not a valid ODS, an exception will be thrown.
                Workbook verificationWorkbook = new Workbook(odsPath);
                // Optionally, we could perform additional checks such as counting worksheets,
                // but successful loading is sufficient for basic compliance verification.
                Console.WriteLine($"Successfully saved and verified \"{Path.GetFileName(odsPath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to convert \"{Path.GetFileName(csvPath)}\": {ex.Message}");
            }

            Console.WriteLine();
        }

        Console.WriteLine("Conversion process completed.");
    }
}
