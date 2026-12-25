using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetAudit
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the path to the Excel file to audit.
        /// If the file does not exist, a sample workbook will be created for demonstration.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Default path when no argument is supplied
                workbookPath = "SampleWorkbook.xlsx";
            }

            // Ensure the Aspose.Cells license is applied if you have one.
            // Uncomment and set the correct path to your license file.
            // ApplyLicense();

            try
            {
                // Load or create the workbook
                Workbook workbook = LoadOrCreateWorkbook(workbookPath);

                // Prepare the audit log file (overwrites any existing file)
                string logFilePath = "WorksheetAuditLog.txt";
                using (StreamWriter logWriter = new StreamWriter(logFilePath, false))
                {
                    Console.WriteLine($"Auditing workbook: {workbookPath}");
                    logWriter.WriteLine($"Audit Timestamp: {DateTime.UtcNow:u}");
                    logWriter.WriteLine($"Workbook: {Path.GetFullPath(workbookPath)}");
                    logWriter.WriteLine("----------------------------------------------------");
                    Console.WriteLine("----------------------------------------------------");

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        string sheetName = sheet.Name;
                        int tabId = sheet.TabId; // Internal identifier for the sheet

                        string line = $"Worksheet Name: \"{sheetName}\", TabId: {tabId}";
                        Console.WriteLine(line);
                        logWriter.WriteLine(line);
                    }

                    logWriter.WriteLine("----------------------------------------------------");
                    Console.WriteLine("Audit completed. Log written to " + Path.GetFullPath(logFilePath));
                }

                // Optionally, save the workbook back (if you made any changes)
                // workbook.Save(workbookPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the audit process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Loads an existing workbook from the specified path.
        /// If the file does not exist, creates a new workbook with sample sheets.
        /// </summary>
        /// <param name="path">Path to the workbook file.</param>
        /// <returns>An instance of <see cref="Workbook"/>.</returns>
        private static Workbook LoadOrCreateWorkbook(string path)
        {
            if (File.Exists(path))
            {
                // Load the existing workbook
                return new Workbook(path);
            }
            else
            {
                // Create a new workbook with three sample worksheets
                Workbook wb = new Workbook(); // default creates one sheet named "Sheet1"
                wb.Worksheets[0].Name = "SampleSheet1";
                wb.Worksheets[0].TabId = 101; // arbitrary TabId for demonstration

                int idx2 = wb.Worksheets.Add();
                wb.Worksheets[idx2].Name = "SampleSheet2";
                wb.Worksheets[idx2].TabId = 102;

                int idx3 = wb.Worksheets.Add();
                wb.Worksheets[idx3].Name = "SampleSheet3";
                wb.Worksheets[idx3].TabId = 103;

                // Save the sample workbook so that subsequent runs can load it
                wb.Save(path);
                Console.WriteLine($"Sample workbook created at \"{Path.GetFullPath(path)}\".");
                return wb;
            }
        }

        /// <summary>
        /// Applies an Aspose.Cells license if a license file is available.
        /// </summary>
        private static void ApplyLicense()
        {
            try
            {
                License license = new License();
                // Replace with the actual path to your license file.
                string licensePath = "Aspose.Total.lic";
                if (File.Exists(licensePath))
                {
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
                else
                {
                    Console.WriteLine("License file not found. Running in evaluation mode.");
                }
            }
            catch (Exception licEx)
            {
                Console.Error.WriteLine("Failed to apply Aspose.Cells license:");
                Console.Error.WriteLine(licEx.Message);
            }
        }
    }
}