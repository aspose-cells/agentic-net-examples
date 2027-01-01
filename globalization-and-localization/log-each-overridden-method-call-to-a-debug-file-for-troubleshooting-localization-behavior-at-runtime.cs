using System;
using System.IO;
using System.Reflection;
using System.Resources;
using System.Globalization;
using Aspose.Cells;

namespace AsposeCellsLocalizationDebug
{
    // Simple static logger that appends messages to a debug file.
    public static class DebugLogger
    {
        private static readonly string LogFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "localization_debug.log");
        private static readonly object _lock = new object();

        public static void Log(string message)
        {
            lock (_lock)
            {
                try
                {
                    File.AppendAllText(LogFilePath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} - {message}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any logging errors – we never want logging to crash the app.
                }
            }
        }
    }

    // Custom ResourceManager that logs every resource lookup.
    public class LoggingResourceManager : ResourceManager
    {
        public LoggingResourceManager(string baseName, Assembly assembly) : base(baseName, assembly)
        {
            DebugLogger.Log($"LoggingResourceManager created for baseName='{baseName}', assembly='{assembly.FullName}'.");
        }

        public override string GetString(string name, CultureInfo culture)
        {
            string result = base.GetString(name, culture);
            DebugLogger.Log($"Resource lookup: Name='{name}', Culture='{culture?.Name ?? "null"}', Result='{result ?? "null"}'.");
            return result;
        }

        public override object GetObject(string name, CultureInfo culture)
        {
            object result = base.GetObject(name, culture);
            DebugLogger.Log($"Resource object lookup: Name='{name}', Culture='{culture?.Name ?? "null"}', ResultType='{result?.GetType().FullName ?? "null"}'.");
            return result;
        }
    }

    class Program
    {
        static void Main()
        {
            // Ensure the debug log starts fresh for each run.
            try
            {
                string logPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "localization_debug.log");
                if (File.Exists(logPath))
                {
                    File.Delete(logPath);
                }
            }
            catch { /* ignore */ }

            DebugLogger.Log("Application started.");

            try
            {
                // Set a custom ResourceManager that logs resource lookups.
                // Adjust the base name if you have an actual .resx file embedded.
                string resourceBaseName = "MyApp.CustomLocale";
                var loggingResMgr = new LoggingResourceManager(resourceBaseName, Assembly.GetExecutingAssembly());
                DebugLogger.Log("Custom ResourceManager instantiated.");

                // Load a workbook – replace the path with any valid Excel file.
                string workbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");
                Workbook workbook;

                if (File.Exists(workbookPath))
                {
                    try
                    {
                        workbook = new Workbook(workbookPath);
                        DebugLogger.Log($"Workbook loaded from '{workbookPath}'.");
                    }
                    catch (Exception ex)
                    {
                        DebugLogger.Log($"Error loading workbook: {ex.Message}");
                        workbook = new Workbook(); // fallback to empty workbook
                    }
                }
                else
                {
                    DebugLogger.Log($"Workbook file not found at '{workbookPath}'. Creating a new empty workbook.");
                    workbook = new Workbook();
                    workbook.Worksheets[0].Cells[0, 0].PutValue("Hello");
                    workbook.Worksheets[0].Cells[0, 1].PutValue("World");
                }

                // Example operation: write a value and recalculate formulas.
                workbook.Worksheets[0].Cells[1, 0].PutValue(123);
                workbook.CalculateFormula();

                // Save the workbook to a temporary file for verification.
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    DebugLogger.Log($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    DebugLogger.Log($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                DebugLogger.Log($"Unexpected error: {ex.Message}");
            }

            DebugLogger.Log("Application exited.");
        }
    }
}