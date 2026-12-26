using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetPaperSizeAssigner
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file paths
                string inputPath;
                string outputPath;

                if (args.Length >= 1 && File.Exists(args[0]))
                {
                    inputPath = args[0];
                    outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                                             Path.GetFileNameWithoutExtension(inputPath) + "_Modified" + Path.GetExtension(inputPath));
                }
                else
                {
                    // No valid input file supplied – create a sample workbook
                    Console.WriteLine("No valid input file provided. Creating a sample workbook.");

                    inputPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleWorkbook.xlsx");
                    outputPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleWorkbook_Modified.xlsx");

                    CreateSampleWorkbook(inputPath);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and set paper size based on name
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Trim possible leading/trailing spaces for reliable comparison
                    string sheetName = sheet.Name?.Trim() ?? string.Empty;

                    if (sheetName.IndexOf("Summary", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        // Assign Letter size
                        sheet.PageSetup.PaperSize = PaperSizeType.PaperLetter;
                        Console.WriteLine($"Worksheet \"{sheetName}\" set to Letter size.");
                    }
                    else
                    {
                        // Assign A4 size
                        sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                        Console.WriteLine($"Worksheet \"{sheetName}\" set to A4 size.");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with a few worksheets for demonstration purposes.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();

            // Default worksheet already exists; rename it
            wb.Worksheets[0].Name = "Data";

            // Add a summary worksheet
            int summaryIndex = wb.Worksheets.Add();
            wb.Worksheets[summaryIndex].Name = "SummaryReport";

            // Add another regular worksheet
            int otherIndex = wb.Worksheets.Add();
            wb.Worksheets[otherIndex].Name = "Details";

            // Populate some cells just to have content
            wb.Worksheets["Data"].Cells["A1"].PutValue("Regular data sheet");
            wb.Worksheets["SummaryReport"].Cells["A1"].PutValue("Summary information");
            wb.Worksheets["Details"].Cells["A1"].PutValue("Additional details");

            // Save the sample workbook
            wb.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created at \"{filePath}\".");
        }
    }
}