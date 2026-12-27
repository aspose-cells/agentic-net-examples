using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    public class WorkbookHelper
    {
        /// <param name="filePath">Full path to the workbook file.</param>
        /// <returns>True if the workbook is encrypted; otherwise, false.</returns>
        public static bool IsWorkbookEncrypted(string filePath)
        {
            // Ensure the file exists before attempting to load it.
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"File not found: {filePath}");

            try
            {
                // Try to load the workbook without providing a password.
                var loadOptions = new LoadOptions(LoadFormat.Auto);
                var wb = new Workbook(filePath, loadOptions);
                // Loaded successfully, so the workbook is not encrypted.
                return false;
            }
            catch (CellsException ex)
            {
                // Check if the exception indicates that a password is required.
                if (!string.IsNullOrEmpty(ex.Message) &&
                    ex.Message.IndexOf("Password required", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true; // Workbook is encrypted.
                }

                // Rethrow any other CellsException.
                throw;
            }
            catch (Exception)
            {
                // Rethrow any unexpected exceptions.
                throw;
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

                // Verify the file exists before processing.
                if (!File.Exists(filePath))
                    throw new FileNotFoundException($"File not found: {filePath}");

                bool isEncrypted = WorkbookHelper.IsWorkbookEncrypted(filePath);
                Console.WriteLine($"Workbook \"{filePath}\" encrypted: {isEncrypted}");
            }
            catch (FileNotFoundException fnfEx)
            {
                Console.WriteLine(fnfEx.Message);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}