using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".json");
            }
            else
            {
                // No arguments supplied – create a temporary workbook for demonstration
                inputPath = Path.Combine(Path.GetTempPath(), "DemoWorkbook.xlsx");
                outputPath = Path.Combine(Path.GetTempPath(), "DemoWorkbook.json");
                CreateDemoWorkbook(inputPath);
                Console.WriteLine($"No input file specified. A demo workbook has been created at: {inputPath}");
            }

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file not found: {inputPath}");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure JSON save options (column headers are included by default)
                JsonSaveOptions jsonOptions = new JsonSaveOptions();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the entire workbook as JSON
                workbook.Save(outputPath, jsonOptions);

                Console.WriteLine("Workbook successfully exported to JSON:");
                Console.WriteLine($"  Input  : {inputPath}");
                Console.WriteLine($"  Output : {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the workbook to JSON:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a header row and a few data rows.
        /// This method is used only when the user does not provide an input file.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateDemoWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Header row
                ws.Cells["A1"].PutValue("ID");
                ws.Cells["B1"].PutValue("Name");
                ws.Cells["C1"].PutValue("Score");

                // Data rows
                ws.Cells["A2"].PutValue(1);
                ws.Cells["B2"].PutValue("Alice");
                ws.Cells["C2"].PutValue(85);

                ws.Cells["A3"].PutValue(2);
                ws.Cells["B3"].PutValue("Bob");
                ws.Cells["C3"].PutValue(92);

                ws.Cells["A4"].PutValue(3);
                ws.Cells["B4"].PutValue("Charlie");
                ws.Cells["C4"].PutValue(78);

                // Ensure the directory exists before saving
                string dir = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                // Save the workbook as XLSX
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create demo workbook:");
                Console.Error.WriteLine(ex.Message);
                Environment.Exit(1);
            }
        }
    }
}