// Title: Loading a password‑protected Excel workbook with Aspose.Cells for .NET and logging authentication errors
// Common Searches: Aspose.Cells .NET open encrypted Excel file with password | C# catch CellsException when workbook password is wrong | log detailed exception information from Aspose.Cells LoadOptions | handle authentication failure for password‑protected XLSX using Aspose.Cells | use LoadOptions.Password to open protected workbook in C#
// Tags: Aspose.Cells load password protected XLSX | C# CellsException handling workbook authentication | LoadOptions.Password usage Aspose.Cells | detailed error logging Aspose.Cells workbook load | detect incorrect Excel password .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPasswordLoadDemo
{
    // The example demonstrates how to configure LoadOptions with a password to open a protected Excel file using Aspose.Cells for .NET, catch CellsException to identify authentication failures, and log comprehensive error details—including exception type, message, source, stack trace, and inner exception—through a dedicated logging method.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: the path to the Excel file and the password to open it.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPasswordLoadDemo.exe <ExcelFilePath> <Password>");
                return;
            }

            string excelFilePath = args[0];
            string password = args[1];

            if (!File.Exists(excelFilePath))
            {
                Console.WriteLine($"Error: The file \"{excelFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Configure load options with the supplied password.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                loadOptions.Password = password;

                // Attempt to load the workbook.
                Workbook workbook = new Workbook(excelFilePath, loadOptions);

                // If we reach this point, the file was opened successfully.
                Console.WriteLine("Workbook loaded successfully.");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                Console.WriteLine("Worksheet names:");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Console.WriteLine($" - {ws.Name}");
                }
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws CellsException for any workbook‑related error,
                // including authentication failures.
                if (ex.Message != null && ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    LogError("Authentication failed: The supplied password is incorrect or the file is not password‑protected.", ex);
                }
                else
                {
                    LogError("Aspose.Cells reported an error while loading the workbook.", ex);
                }
            }
            catch (Exception ex)
            {
                // Catch any other unexpected exceptions.
                LogError("An unexpected error occurred while loading the workbook.", ex);
            }
        }

        /// <param name="contextMessage">A short description of the error context.</param>
        /// <param name="ex">The exception to log.</param>
        private static void LogError(string contextMessage, Exception ex)
        {
            Console.WriteLine("=== ERROR ===");
            Console.WriteLine(contextMessage);
            Console.WriteLine($"Exception Type : {ex.GetType().FullName}");
            Console.WriteLine($"Message        : {ex.Message}");
            Console.WriteLine($"Source         : {ex.Source}");
            Console.WriteLine($"StackTrace     :{Environment.NewLine}{ex.StackTrace}");

            if (ex.InnerException != null)
            {
                Console.WriteLine("--- Inner Exception ---");
                Console.WriteLine($"Message    : {ex.InnerException.Message}");
                Console.WriteLine($"StackTrace :{Environment.NewLine}{ex.InnerException.StackTrace}");
            }

            Console.WriteLine("=== END OF ERROR ===");
        }
    }
}
