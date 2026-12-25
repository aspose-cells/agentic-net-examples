using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetPageSetupReport
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: WorksheetPageSetupReport.exe [inputWorkbookPath] [outputReportPath]
        /// If no arguments are supplied, the program looks for "input.xlsx" in the executable directory
        /// and writes the report to "PageSetupReport.txt" in the same directory.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output paths
            string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(exeDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(exeDirectory, "PageSetupReport.txt");

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input workbook not found at \"{inputPath}\".");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare the report content
                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    writer.WriteLine("Worksheet PageSetup Report");
                    writer.WriteLine($"Generated on: {DateTime.Now}");
                    writer.WriteLine($"Source workbook: {Path.GetFullPath(inputPath)}");
                    writer.WriteLine(new string('=', 60));
                    writer.WriteLine($"{"Worksheet",-30} {"PaperSize",-20} {"FitToPagesWide",-15} {"FitToPagesTall",-15}");
                    writer.WriteLine(new string('-', 80));

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Access the PageSetup object
                        PageSetup setup = sheet.PageSetup;

                        // PaperSize is an enum (PaperSizeType). Convert to its name for readability.
                        string paperSizeName = setup.PaperSize.ToString();

                        // FitToPagesWide and FitToPagesTall are integers. A value of 0 means "no fit".
                        int fitWide = setup.FitToPagesWide;
                        int fitTall = setup.FitToPagesTall;

                        // Write a line for the current worksheet
                        writer.WriteLine($"{sheet.Name,-30} {paperSizeName,-20} {fitWide,-15} {fitTall,-15}");
                    }

                    writer.WriteLine(new string('=', 60));
                }

                Console.WriteLine($"Report successfully generated at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}