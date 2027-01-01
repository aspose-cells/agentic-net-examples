// Title: Log Aspose.Cells workbook warnings to a text file using a custom IWarningCallback in C#
// Common Searches: how to implement IWarningCallback in Aspose.Cells to write warnings to a log file | Aspose.Cells C# example for capturing load and rendering warnings | save workbook as HTML with custom warning callback that logs to text | record Aspose.Cells warning messages during image rendering in .NET | thread‑safe file logging for Aspose.Cells warning callback in C#
// Tags: custom IWarningCallback implementation Aspose.Cells | log workbook warnings to text file C# | Aspose.Cells HTML save warning callback | Aspose.Cells image rendering warning logging | thread‑safe file write in warning callback

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WarningCallbackDemo
{
    // Custom warning callback that logs each warning to a text file.
    // The example defines a FileWarningCallback class that implements Aspose.Cells.IWarningCallback. Each warning is timestamped and appended to a specified log file in a thread‑safe manner, with optional console output. The callback is attached to HtmlSaveOptions.WarningCallback for HTML export and to ImageOrPrintOptions.WarningCallback for image rendering, ensuring that any load, save, or rendering warnings are recorded to the log file.
    public class FileWarningCallback : IWarningCallback
    {
        private readonly string _logFilePath;
        private readonly object _lockObj = new object();

        public FileWarningCallback(string logFilePath)
        {
            _logFilePath = logFilePath ?? throw new ArgumentNullException(nameof(logFilePath));

            // Ensure the directory exists.
            string directory = Path.GetDirectoryName(_logFilePath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Start with a fresh log file.
            File.WriteAllText(_logFilePath,
                $"Warning Log - Created on {DateTime.Now:yyyy-MM-dd HH:mm:ss}{Environment.NewLine}");
        }

        // This method is called by Aspose.Cells whenever a warning occurs.
        public void Warning(WarningInfo warningInfo)
        {
            if (warningInfo == null) return;

            string logEntry = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Type: {warningInfo.Type}, " +
                              $"Description: {warningInfo.Description}{Environment.NewLine}";

            // Write the warning to the log file in a thread‑safe manner.
            lock (_lockObj)
            {
                File.AppendAllText(_logFilePath, logEntry);
            }

            // Also write to console for immediate feedback.
            Console.WriteLine($"Warning captured: {warningInfo.Type} - {warningInfo.Description}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths used in the demo.
            string outputHtml = "WarningCallbackDemo.html";
            string warningLog = "warning_log.txt";

            // Declare workbook and sheet at method scope so they can be reused later.
            Workbook workbook = null;
            Worksheet sheet = null;

            try
            {
                // 1. Create a new workbook and add some data.
                workbook = new Workbook();
                sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Sample data");
                sheet.Cells["A2"].PutValue("Another cell");

                // 2. Introduce a situation that will generate a warning.
                //    Setting PrintTitleRows for HTML output is unsupported and will raise a warning.
                sheet.PageSetup.PrintTitleRows = "$1:$1";

                // 3. Prepare save options and attach the custom warning callback.
                HtmlSaveOptions saveOptions = new HtmlSaveOptions
                {
                    // Assign the callback that logs warnings to a file.
                    WarningCallback = new FileWarningCallback(warningLog)
                };

                // 4. Save the workbook. The warning generated in step 2 will be routed to our callback.
                workbook.Save(outputHtml, saveOptions);

                Console.WriteLine($"Workbook saved to '{outputHtml}'.");
                Console.WriteLine($"Warnings (if any) have been logged to '{warningLog}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is written to console and also logged.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex);

                try
                {
                    File.AppendAllText(warningLog,
                        $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] EXCEPTION: {ex}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any secondary errors while logging.
                }
            }

            // Demonstrate that the callback also works during rendering (optional).
            // This part is independent of the HTML save and shows usage with ImageOrPrintOptions.
            try
            {
                if (workbook == null || sheet == null)
                {
                    // Safety check – if previous step failed, create a minimal workbook.
                    workbook = new Workbook();
                    sheet = workbook.Worksheets[0];
                }

                // Create rendering options with the same callback.
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    WarningCallback = new FileWarningCallback(warningLog)
                };

                // Force a warning by using a non‑existent font.
                Style style = workbook.CreateStyle();
                style.Font.Name = "NonExistentFontXYZ";
                sheet.Cells["B1"].SetStyle(style);
                sheet.Cells["B1"].PutValue("Text with missing font");

                // Render the first sheet to an image.
                SheetRender renderer = new SheetRender(sheet, renderOptions);
                string imagePath = "rendered_sheet.png";
                renderer.ToImage(0, imagePath);

                Console.WriteLine($"Sheet rendered to image '{imagePath}'.");
                Console.WriteLine($"Any rendering warnings have also been logged to '{warningLog}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Rendering error:");
                Console.WriteLine(ex);

                try
                {
                    File.AppendAllText(warningLog,
                        $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] RENDERING EXCEPTION: {ex}{Environment.NewLine}");
                }
                catch { }
            }
        }
    }
}
