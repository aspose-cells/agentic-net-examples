using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace JsonFlattenExample
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        /// <param name="args">
        /// args[0] - path to the source JSON file (nested structure).  
        /// args[1] - path where the flattened JSON will be saved.  
        /// If arguments are omitted, default file names "nested.json" and "flattened.json" are used in the executable directory.
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string inputJsonPath = args.Length > 0
                ? args[0]
                : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "nested.json");
            string outputJsonPath = args.Length > 1
                ? args[1]
                : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "flattened.json");

            // Validate input file existence
            if (!File.Exists(inputJsonPath))
            {
                Console.WriteLine($"Error: Input JSON file not found at \"{inputJsonPath}\"");
                return;
            }

            try
            {
                // Read the nested JSON content
                string nestedJson = File.ReadAllText(inputJsonPath);

                // Create a new workbook – it will be used only as a container for the JSON data
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure JSON layout options to flatten the structure.
                JsonLayoutOptions layoutOptions = new JsonLayoutOptions
                {
                    ArrayAsTable = true,
                    ConvertNumericOrDate = true,
                    IgnoreTitle = true
                };

                // Import the nested JSON into the worksheet starting at cell A1
                JsonUtility.ImportData(nestedJson, worksheet.Cells, 0, 0, layoutOptions);

                // Determine the used range that now holds the flattened data
                Aspose.Cells.Range usedRange = worksheet.Cells.MaxDisplayRange;

                // Export the used range back to JSON using ExportRangeToJsonOptions
                ExportRangeToJsonOptions exportOptions = new ExportRangeToJsonOptions();
                string flattenedJson = JsonUtility.ExportRangeToJson(usedRange, exportOptions);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputJsonPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the flattened JSON to the specified output file
                File.WriteAllText(outputJsonPath, flattenedJson);

                Console.WriteLine($"Successfully flattened JSON.\nInput : {inputJsonPath}\nOutput: {outputJsonPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the JSON:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}