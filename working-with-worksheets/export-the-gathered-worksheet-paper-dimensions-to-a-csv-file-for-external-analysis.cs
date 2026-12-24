using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetPaperDimensions
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: ExportWorksheetPaperDimensions.exe <inputWorkbookPath> <outputCsvPath>
        /// If arguments are omitted, the program will create a sample workbook and export its dimensions.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                string workbookPath;
                string csvPath;

                // Determine input and output paths
                if (args.Length >= 2)
                {
                    workbookPath = args[0];
                    csvPath = args[1];
                }
                else
                {
                    // No arguments supplied – create a temporary workbook for demonstration
                    workbookPath = Path.Combine(Path.GetTempPath(), "DemoWorkbook.xlsx");
                    csvPath = Path.Combine(Path.GetTempPath(), "WorksheetPaperDimensions.csv");
                    CreateDemoWorkbook(workbookPath);
                    Console.WriteLine($"No arguments supplied. Created demo workbook at: {workbookPath}");
                }

                // Verify that the workbook file exists before loading
                if (!File.Exists(workbookPath))
                {
                    Console.Error.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(workbookPath);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }

                // Prepare CSV file
                using (StreamWriter writer = new StreamWriter(csvPath, false, System.Text.Encoding.UTF8))
                {
                    // Write CSV header
                    writer.WriteLine("WorksheetName,PaperSize,Orientation,PaperWidthInches,PaperHeightInches");

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Access PageSetup
                        PageSetup setup = sheet.PageSetup;

                        // PaperSize enum name (e.g., PaperA4)
                        string paperSizeName = setup.PaperSize.ToString();

                        // Orientation enum name (Portrait or Landscape)
                        string orientationName = setup.Orientation.ToString();

                        // PaperWidth and PaperHeight are in inches. If they are zero, they represent standard sizes.
                        double widthInches = setup.PaperWidth;
                        double heightInches = setup.PaperHeight;

                        if (Math.Abs(widthInches) < 0.0001 && Math.Abs(heightInches) < 0.0001)
                        {
                            // Use known dimensions for common paper sizes
                            GetStandardPaperDimensions(setup.PaperSize, out widthInches, out heightInches);
                        }

                        // Write a CSV line
                        writer.WriteLine($"{EscapeCsv(sheet.Name)},{paperSizeName},{orientationName},{widthInches:F2},{heightInches:F2}");
                    }
                }

                Console.WriteLine($"Worksheet paper dimensions exported successfully to: {csvPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few worksheets and custom page setups for demo purposes.
        /// </summary>
        private static void CreateDemoWorkbook(string filePath)
        {
            Workbook wb = new Workbook();

            // First sheet – default A4 portrait
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "DefaultA4";
            ws1.PageSetup.PaperSize = PaperSizeType.PaperA4;
            ws1.PageSetup.Orientation = PageOrientationType.Portrait;

            // Second sheet – A3 landscape
            Worksheet ws2 = wb.Worksheets.Add("A3Landscape");
            ws2.PageSetup.PaperSize = PaperSizeType.PaperA3;
            ws2.PageSetup.Orientation = PageOrientationType.Landscape;

            // Third sheet – standard Letter size (custom sizes are not set due to read‑only properties)
            Worksheet ws3 = wb.Worksheets.Add("Letter");
            ws3.PageSetup.PaperSize = PaperSizeType.PaperLetter;
            ws3.PageSetup.Orientation = PageOrientationType.Portrait;

            wb.Save(filePath, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Provides width and height (in inches) for common paper sizes.
        /// </summary>
        private static void GetStandardPaperDimensions(PaperSizeType paperSize, out double widthInches, out double heightInches)
        {
            // Values are taken from ISO 216 and US standards.
            switch (paperSize)
            {
                case PaperSizeType.PaperA3:
                    widthInches = 11.7;
                    heightInches = 16.5;
                    break;
                case PaperSizeType.PaperA4:
                    widthInches = 8.27;
                    heightInches = 11.69;
                    break;
                case PaperSizeType.PaperA5:
                    widthInches = 5.83;
                    heightInches = 8.27;
                    break;
                case PaperSizeType.PaperA6:
                    widthInches = 4.13;
                    heightInches = 5.83;
                    break;
                case PaperSizeType.PaperLetter:
                    widthInches = 8.5;
                    heightInches = 11.0;
                    break;
                case PaperSizeType.PaperLegal:
                    widthInches = 8.5;
                    heightInches = 14.0;
                    break;
                case PaperSizeType.PaperTabloid:
                    widthInches = 11.0;
                    heightInches = 17.0;
                    break;
                default:
                    // Fallback to zero – caller may decide how to handle it.
                    widthInches = 0;
                    heightInches = 0;
                    break;
            }
        }

        /// <summary>
        /// Escapes a CSV field according to RFC 4180.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field == null)
                return "";

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return field;
            }
        }
    }
}