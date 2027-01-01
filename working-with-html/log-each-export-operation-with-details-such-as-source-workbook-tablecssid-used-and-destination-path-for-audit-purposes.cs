// Title: C# example: Log Aspose.Cells HTML export details (source workbook, TableCssId, destination) to a CSV audit file
// Common Searches: how to generate an audit CSV log for Aspose.Cells HTML export in C# | record source workbook path and TableCssId when saving as HTML with Aspose.Cells | C# Aspose.Cells export multiple workbooks to HTML with success/failure logging | using reflection to set HtmlSaveOptions.TableCssId in Aspose.Cells | create a CSV audit trail for workbook‑to‑HTML conversion using Aspose.Cells
// Tags: Aspose.Cells HTML export audit CSV | log workbook conversion details Aspose.Cells | TableCssId reflection HtmlSaveOptions | C# export workbook to HTML with logging | audit trail for Aspose.Cells HTML output

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace AsposeCellsExportLogger
{
    // The sample program accepts a TableCssId, a destination folder, and one or more source workbook files via command line. It creates an "export_audit.log" CSV in the destination, writes a header, and for each workbook loads it with Aspose.Cells, optionally sets HtmlSaveOptions.TableCssId via reflection, saves the workbook as an HTML file, and records a SUCCESS or FAILURE entry with UTC timestamp, source path, TableCssId, destination path, status and message.
    class Program
    {
        // Path to the audit log file (created inside the destination folder)
        private static string LogFilePath = string.Empty;

        static void Main(string[] args)
        {
            try
            {
                // Expected arguments:
                // args[0] - TableCssId (string, can be empty)
                // args[1] - Destination folder for exported files
                // args[2...] - One or more source workbook file paths
                if (args.Length < 3)
                {
                    Console.WriteLine("Usage: AsposeCellsExportLogger <TableCssId> <DestinationFolder> <SourceWorkbook1> [<SourceWorkbook2> ...]");
                    return;
                }

                string tableCssId = args[0];
                string destinationFolder = args[1];

                // Ensure destination folder exists
                if (!Directory.Exists(destinationFolder))
                {
                    Directory.CreateDirectory(destinationFolder);
                }

                // Initialize audit log
                LogFilePath = Path.Combine(destinationFolder, "export_audit.log");
                using (var logWriter = new StreamWriter(LogFilePath, append: true))
                {
                    WriteLogHeader(logWriter);
                }

                // Process each source workbook
                for (int i = 2; i < args.Length; i++)
                {
                    string sourcePath = args[i];
                    ExportWorkbook(sourcePath, destinationFolder, tableCssId);
                }

                Console.WriteLine("Export completed. Audit log written to: " + LogFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Fatal error: " + ex.Message);
                // Attempt to log the fatal error
                try
                {
                    using (var logWriter = new StreamWriter(LogFilePath, append: true))
                    {
                        WriteLogEntry(
                            logWriter,
                            DateTime.UtcNow.ToString("o"),
                            "N/A",
                            "N/A",
                            "N/A",
                            "FAILURE",
                            $"Fatal error: {ex}");
                    }
                }
                catch
                {
                    // Swallow any logging errors
                }
            }
        }

        private static void ExportWorkbook(string sourcePath, string destinationFolder, string tableCssId)
        {
            string timestamp = DateTime.UtcNow.ToString("o");
            string destinationPath = "N/A";

            try
            {
                if (!File.Exists(sourcePath))
                {
                    LogFailure(timestamp, sourcePath, tableCssId, destinationPath, "Source file does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);

                // Prepare HTML save options
                HtmlSaveOptions saveOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true
                };

                // Attempt to set TableCssId if the property exists (future SDK versions)
                SetPropertyIfExists(saveOptions, "TableCssId", tableCssId);

                // Determine destination file name
                string outputFileName = Path.GetFileNameWithoutExtension(sourcePath) + ".html";
                destinationPath = Path.Combine(destinationFolder, outputFileName);

                // Save the workbook as HTML
                workbook.Save(destinationPath, saveOptions);

                // Log success
                LogSuccess(timestamp, sourcePath, tableCssId, destinationPath);
            }
            catch (Exception ex)
            {
                // Log failure with exception details
                LogFailure(timestamp, sourcePath, tableCssId, destinationPath, ex.Message);
            }
        }

        private static void WriteLogHeader(StreamWriter writer)
        {
            writer.WriteLine("TimestampUtc,SourceWorkbook,TableCssId,DestinationPath,Status,Message");
        }

        /// <summary>
        /// Writes a successful export entry to the audit log.
        /// </summary>
        private static void LogSuccess(string timestamp, string source, string tableCssId, string destination)
        {
            using (var writer = new StreamWriter(LogFilePath, append: true))
            {
                WriteLogEntry(writer, timestamp, source, tableCssId, destination, "SUCCESS", "Export completed.");
            }
        }

        /// <summary>
        /// Writes a failed export entry to the audit log.
        /// </summary>
        private static void LogFailure(string timestamp, string source, string tableCssId, string destination, string message)
        {
            using (var writer = new StreamWriter(LogFilePath, append: true))
            {
                WriteLogEntry(writer, timestamp, source, tableCssId, destination, "FAILURE", message);
            }
        }

        /// <summary>
        /// Helper to write a single CSV line.
        /// </summary>
        private static void WriteLogEntry(StreamWriter writer, string timestamp, string source, string tableCssId, string destination, string status, string message)
        {
            // Escape commas and quotes in fields by surrounding with double quotes
            string Escape(string s) => $"\"{s?.Replace("\"", "\"\"")}\"";

            writer.WriteLine($"{Escape(timestamp)},{Escape(source)},{Escape(tableCssId)},{Escape(destination)},{Escape(status)},{Escape(message)}");
        }

        /// <summary>
        /// Uses reflection to set a property if it exists on the target object.
        /// This avoids compile‑time errors when the SDK version does not expose the property.
        /// </summary>
        private static void SetPropertyIfExists(object target, string propertyName, object value)
        {
            if (target == null) return;

            PropertyInfo prop = target.GetType().GetProperty(propertyName, BindingFlags.Public | BindingFlags.Instance);
            if (prop != null && prop.CanWrite)
            {
                try
                {
                    prop.SetValue(target, Convert.ChangeType(value, prop.PropertyType));
                }
                catch
                {
                    // Silently ignore if conversion fails – the property is optional.
                }
            }
        }
    }
}
