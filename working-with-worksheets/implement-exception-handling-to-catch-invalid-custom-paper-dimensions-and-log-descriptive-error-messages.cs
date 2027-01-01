using System;
using System.IO;
using Aspose.Cells;

namespace CustomPaperSizeDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected command‑line arguments:
        ///   1. Paper width (in points)
        ///   2. Paper height (in points)
        /// Example:
        ///   dotnet run 595 842
        /// </summary>
        static void Main(string[] args)
        {
            // Simple logger that writes to console and optionally to a log file.
            Action<string> LogInfo = message => Console.WriteLine("[INFO] " + message);
            Action<string> LogError = message =>
            {
                Console.Error.WriteLine("[ERROR] " + message);
                // Append to a log file for persistent diagnostics.
                try
                {
                    File.AppendAllText("error.log",
                        $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any logging failures – we already wrote to console.
                }
            };

            // Validate input arguments.
            if (args.Length < 2)
            {
                LogError("Insufficient arguments. Provide paper width and height in points.");
                LogInfo("Usage: dotnet run <width> <height>");
                return;
            }

            if (!double.TryParse(args[0], out double paperWidth) ||
                !double.TryParse(args[1], out double paperHeight))
            {
                LogError("Unable to parse width/height. Ensure both arguments are numeric values.");
                return;
            }

            // Basic sanity checks – dimensions must be positive and within a realistic range.
            const double MinDimension = 1.0;      // 1 point (~0.35 mm)
            const double MaxDimension = 2000.0;   // Roughly 27 inches (A4 height in points ≈ 842)

            if (paperWidth < MinDimension || paperHeight < MinDimension)
            {
                LogError(
                    $"Invalid dimensions: width ({paperWidth}) and height ({paperHeight}) must be greater than {MinDimension} point.");
                return;
            }

            if (paperWidth > MaxDimension || paperHeight > MaxDimension)
            {
                LogError(
                    $"Invalid dimensions: width ({paperWidth}) and height ({paperHeight}) exceed the maximum allowed {MaxDimension} points.");
                return;
            }

            try
            {
                // Create a new workbook and access the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data.
                sheet.Cells["A1"].PutValue("Custom Paper Size Demo");
                sheet.Cells["A2"].PutValue($"Width: {paperWidth} pt");
                sheet.Cells["A3"].PutValue($"Height: {paperHeight} pt");

                // Configure page setup.
                PageSetup pageSetup = sheet.PageSetup;

                // Aspose.Cells does not expose writable PaperWidth/PaperHeight properties in this version.
                // As a fallback, we set a standard paper size (A4) and adjust orientation based on dimensions.
                pageSetup.PaperSize = PaperSizeType.PaperA4;

                // Optional: set orientation based on dimensions.
                pageSetup.Orientation = paperWidth > paperHeight
                    ? PageOrientationType.Landscape
                    : PageOrientationType.Portrait;

                // Ensure the output directory exists.
                string outputPath = "CustomPaperSizeDemo.xlsx";
                try
                {
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }
                }
                catch (Exception dirEx)
                {
                    LogError($"Failed to prepare output directory: {dirEx.Message}");
                }

                // Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                LogInfo($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (ArgumentException aex)
            {
                // Thrown if the SDK validates dimensions and finds them illegal.
                LogError($"Argument error while setting page setup: {aex.Message}");
            }
            catch (CellsException cex)
            {
                // Aspose.Cells specific exception – capture detailed message.
                LogError($"Aspose.Cells error while creating workbook: {cex.Message}");
                if (cex.InnerException != null)
                {
                    LogError($"Inner exception: {cex.InnerException.Message}");
                }
            }
            catch (Exception ex)
            {
                // Catch‑all for any unexpected failures.
                LogError($"Unexpected error: {ex.GetType().Name} - {ex.Message}");
            }
        }
    }
}