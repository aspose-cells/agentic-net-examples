using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace LoadWarningsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the Excel file to load.
            string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

            // Verify that the file exists before attempting to load.
            if (!File.Exists(filePath))
            {
                Console.Error.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Prepare load options with a warning callback to capture load warnings.
                LoadOptions loadOptions = new LoadOptions();
                var warningCollector = new WarningCollector();
                loadOptions.WarningCallback = warningCollector;

                // Load the workbook using the load options.
                Workbook workbook = new Workbook(filePath, loadOptions);

                // Output any captured load warnings.
                if (warningCollector.Warnings.Count > 0)
                {
                    Console.WriteLine($"Load warnings for \"{Path.GetFileName(filePath)}\":");
                    foreach (WarningInfo warning in warningCollector.Warnings)
                    {
                        Console.WriteLine($"- Description : {warning.Description}");
                        Console.WriteLine($"  Warning Type: {warning.Type}");
                    }
                }
                else
                {
                    Console.WriteLine($"No load warnings were generated for \"{Path.GetFileName(filePath)}\".");
                }
            }
            catch (Exception ex)
            {
                // Output any exception that occurs during loading.
                Console.Error.WriteLine($"An exception occurred while loading the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        // Custom warning callback that stores warnings for later inspection.
        private class WarningCollector : IWarningCallback
        {
            public List<WarningInfo> Warnings { get; } = new List<WarningInfo>();

            public void Warning(WarningInfo warningInfo)
            {
                Warnings.Add(warningInfo);
            }
        }
    }
}