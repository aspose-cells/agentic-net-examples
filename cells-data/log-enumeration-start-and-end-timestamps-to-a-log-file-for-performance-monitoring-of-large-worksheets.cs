// Title: Logging worksheet enumeration start and end timestamps with Aspose.Cells in C# to measure processing duration
// Common Searches: C# log start and end time of worksheet cell enumeration using Aspose.Cells | measure processing time of large Excel worksheets with Aspose.Cells enumeration | Aspose.Cells IPageSavingCallback log page save events during PDF export in .NET | record worksheet enumeration duration to a file with Aspose.Cells .NET | performance monitoring of Excel workbook loading and cell iteration using Aspose.Cells C#
// Tags: worksheet cell enumeration timing Aspose.Cells | Aspose.Cells performance logging C# | IPageSavingCallback PDF rendering logging Aspose.Cells | log enumeration duration Excel .NET | single sheet workbook PDF export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetPerformanceMonitor
{
    // The example loads an Excel workbook with Aspose.Cells, writes a UTC start timestamp before iterating every cell of each worksheet, records an end timestamp, calculates the elapsed milliseconds, and logs all entries to a configurable file. It also implements IPageSavingCallback to log page‑start and page‑end events while rendering each worksheet to a separate PDF using PdfSaveOptions. This provides detailed performance monitoring for large worksheets in a .NET application.
    public static class WorksheetEnumerator
    {
        /// <param name="worksheet">The worksheet to enumerate.</param>
        /// <param name="logWriter">The writer used for logging.</param>
        public static void EnumerateCells(Worksheet worksheet, StreamWriter logWriter)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (logWriter == null) throw new ArgumentNullException(nameof(logWriter));

            try
            {
                // Log start timestamp
                DateTime startTime = DateTime.UtcNow;
                logWriter.WriteLine($"{startTime:O} - Enumeration START for worksheet \"{worksheet.Name}\"");
                logWriter.Flush();

                // Perform enumeration
                Cells cells = worksheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        // Access the cell to force any lazy loading/computation
                        Cell cell = cells[row, col];
                        var _ = cell.Value;
                    }
                }

                // Log end timestamp
                DateTime endTime = DateTime.UtcNow;
                logWriter.WriteLine($"{endTime:O} - Enumeration END for worksheet \"{worksheet.Name}\"");
                logWriter.WriteLine($"Duration: {(endTime - startTime).TotalMilliseconds} ms");
                logWriter.Flush();
            }
            catch (Exception ex)
            {
                logWriter.WriteLine($"{DateTime.UtcNow:O} - Error enumerating worksheet \"{worksheet.Name}\": {ex.Message}");
                logWriter.Flush();
            }
        }
    }

    /// <summary>
    /// Implements IPageSavingCallback to log page rendering timestamps.
    /// </summary>
    public class PageSavingLogger : IPageSavingCallback
    {
        private readonly StreamWriter _logWriter;

        public PageSavingLogger(StreamWriter logWriter)
        {
            _logWriter = logWriter ?? throw new ArgumentNullException(nameof(logWriter));
        }

        public void PageStartSaving(PageStartSavingArgs args)
        {
            _logWriter.WriteLine($"{DateTime.UtcNow:O} - Page START saving. Index={args.PageIndex}, IsToOutput={args.IsToOutput}");
            _logWriter.Flush();
        }

        public void PageEndSaving(PageEndSavingArgs args)
        {
            _logWriter.WriteLine($"{DateTime.UtcNow:O} - Page END   saving. Index={args.PageIndex}, HasMorePages={args.HasMorePages}");
            _logWriter.Flush();
        }
    }

    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: WorksheetPerformanceMonitor.exe <inputWorkbookPath> [logFilePath]
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorksheetPerformanceMonitor.exe <inputWorkbookPath> [logFilePath]");
                return;
            }

            string workbookPath = args[0];
            string logPath = args.Length >= 2 ? args[1] : "performance.log";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Ensure the log file directory exists
                string logDir = Path.GetDirectoryName(Path.GetFullPath(logPath));
                if (!string.IsNullOrEmpty(logDir) && !Directory.Exists(logDir))
                {
                    Directory.CreateDirectory(logDir);
                }

                using (var logWriter = new StreamWriter(logPath, append: true))
                {
                    logWriter.WriteLine($"=== Run started at {DateTime.UtcNow:O} ===");
                    logWriter.Flush();

                    // Load workbook
                    var loadOptions = new LoadOptions(LoadFormat.Xlsx);
                    Workbook workbook = new Workbook(workbookPath, loadOptions);
                    logWriter.WriteLine($"{DateTime.UtcNow:O} - Loaded workbook \"{workbookPath}\" with {workbook.Worksheets.Count} worksheet(s).");
                    logWriter.Flush();

                    // Enumerate each worksheet
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        WorksheetEnumerator.EnumerateCells(ws, logWriter);
                    }

                    // OPTIONAL: Render each worksheet to PDF while logging page callbacks
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        try
                        {
                            string pdfOutput = Path.Combine(
                                Path.GetDirectoryName(workbookPath) ?? string.Empty,
                                $"{Path.GetFileNameWithoutExtension(workbookPath)}_{ws.Name}.pdf");

                            var pdfOptions = new PdfSaveOptions
                            {
                                PageSavingCallback = new PageSavingLogger(logWriter)
                            };

                            logWriter.WriteLine($"{DateTime.UtcNow:O} - Starting PDF render for worksheet \"{ws.Name}\" to \"{pdfOutput}\".");
                            logWriter.Flush();

                            // Create a temporary workbook containing only the current sheet
                            Workbook singleSheetWb = new Workbook();
                            // Add a copy of the current worksheet by name (API expects a string)
                            singleSheetWb.Worksheets.AddCopy(ws.Name);
                            // Remove the default empty sheet that exists in a new workbook
                            singleSheetWb.Worksheets.RemoveAt(0);

                            // Save the single‑sheet workbook as PDF
                            singleSheetWb.Save(pdfOutput, pdfOptions);

                            logWriter.WriteLine($"{DateTime.UtcNow:O} - Completed PDF render for worksheet \"{ws.Name}\".");
                            logWriter.Flush();
                        }
                        catch (Exception ex)
                        {
                            logWriter.WriteLine($"{DateTime.UtcNow:O} - Error rendering worksheet \"{ws.Name}\" to PDF: {ex.Message}");
                            logWriter.Flush();
                        }
                    }

                    logWriter.WriteLine($"=== Run finished at {DateTime.UtcNow:O} ===");
                    logWriter.Flush();
                }

                Console.WriteLine($"Performance logging completed. See log file at \"{logPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
