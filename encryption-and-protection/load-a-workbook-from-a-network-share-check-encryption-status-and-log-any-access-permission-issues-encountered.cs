// Title: Load an Excel workbook from a UNC network share, detect encryption, and log access‑permission errors using Aspose.Cells for .NET
// Common Searches: asp.net load excel file from UNC path with Aspose.Cells | determine if an Excel workbook is encrypted using Aspose.Cells .NET | catch UnauthorizedAccessException when opening a workbook on a network share | log Aspose.Cells workbook loading failures to a text file in C# | handle password‑protected Excel files with LoadOptions in Aspose.Cells
// Tags: load workbook from UNC share Aspose.Cells | check workbook encryption Aspose.Cells | handle unauthorized access Aspose.Cells | log workbook load errors C# | detect password‑protected Excel Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookNetworkLoader
{
    // The example shows how to specify a UNC path, verify file existence, and load an Excel workbook with Aspose.Cells LoadOptions. After loading, it reads Workbook.Settings.IsEncrypted to report encryption status and displays basic worksheet details. It includes robust error handling for UnauthorizedAccessException, IOException, and CellsException (including password‑required scenarios) and logs detailed error information to both the console and a persistent log file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Define the UNC path to the workbook.
            //    Example: \\fileserver\shared\reports\MonthlyReport.xlsx
            // -----------------------------------------------------------------
            string networkPath = @"\\fileserver\shared\reports\MonthlyReport.xlsx";

            // Optional: allow path override via command line.
            if (args.Length > 0)
            {
                networkPath = args[0];
            }

            Console.WriteLine($"Attempting to load workbook from: {networkPath}");

            // -----------------------------------------------------------------
            // 2. Verify that the file exists before attempting to load it.
            // -----------------------------------------------------------------
            if (!File.Exists(networkPath))
            {
                LogError("The specified workbook file was not found.", new FileNotFoundException(networkPath));
                Console.WriteLine("Processing completed. Press any key to exit.");
                Console.ReadKey();
                return;
            }

            // -----------------------------------------------------------------
            // 3. Prepare LoadOptions (no password supplied – we only want to know
            //    whether the file is encrypted).
            // -----------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions();

            try
            {
                // -----------------------------------------------------------------
                // 4. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(networkPath, loadOptions);

                // -----------------------------------------------------------------
                // 5. Check encryption status via WorkbookSettings.
                // -----------------------------------------------------------------
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook loaded successfully. Encrypted: {isEncrypted}");

                // -----------------------------------------------------------------
                // 6. Show a few basic properties to prove the file is usable.
                // -----------------------------------------------------------------
                Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");
                Console.WriteLine($"First sheet name: {workbook.Worksheets[0].Name}");
            }
            catch (UnauthorizedAccessException uae)
            {
                // Permission problem – log details.
                LogError("Access denied while trying to read the workbook.", uae);
            }
            catch (IOException ioex)
            {
                // Covers network‑related I/O errors (e.g., share unavailable)
                LogError("I/O error while accessing the network share.", ioex);
            }
            catch (CellsException cex) // Handles password‑required or other Cells errors
            {
                if (cex.Message != null && cex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("The workbook is encrypted and requires a password to open.");
                    Console.ResetColor();
                }
                else
                {
                    LogError("Aspose.Cells error while loading the workbook.", cex);
                }
            }
            catch (Exception ex)
            {
                // Catch‑all for any other unexpected issues.
                LogError("An unexpected error occurred while loading the workbook.", ex);
            }

            Console.WriteLine("Processing completed. Press any key to exit.");
            Console.ReadKey();
        }

        /// <param name="message">Human‑readable description of the problem.</param>
        /// <param name="ex">The exception that was caught.</param>
        private static void LogError(string message, Exception ex)
        {
            // Log to console
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine($"ERROR: {message}");
            Console.WriteLine($"Exception Type: {ex.GetType().FullName}");
            Console.WriteLine($"Message: {ex.Message}");
            Console.WriteLine($"StackTrace: {ex.StackTrace}");
            Console.ResetColor();

            // Additionally, write to a simple text log file in the application folder.
            try
            {
                string logFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "WorkbookLoadErrors.log");
                string logEntry = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}{Environment.NewLine}" +
                                  $"Exception: {ex}{Environment.NewLine}{Environment.NewLine}";
                File.AppendAllText(logFile, logEntry);
            }
            catch
            {
                // Silently ignore logging failures to avoid secondary crashes.
            }
        }
    }
}
