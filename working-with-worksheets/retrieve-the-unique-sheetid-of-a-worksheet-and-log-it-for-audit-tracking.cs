using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetIdAudit
{
    class Program
    {
        // Path to the workbook to process. Change as needed or pass as a command‑line argument.
        private const string DefaultWorkbookPath = "SampleWorkbook.xlsx";

        // Path to the audit log file.
        private const string AuditLogPath = "audit.log";

        static void Main(string[] args)
        {
            try
            {
                // Determine workbook path.
                string workbookPath = args.Length > 0 ? args[0] : DefaultWorkbookPath;

                // Ensure the workbook exists; if not, create a minimal one.
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook not found at '{workbookPath}'. Creating a new workbook.");
                    CreateSampleWorkbook(workbookPath);
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Choose the worksheet to audit. Here we use the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the unique identifiers.
                string uniqueId = worksheet.UniqueId;
                int tabId = worksheet.TabId;

                // If UniqueId is empty, generate and assign one, then save.
                if (string.IsNullOrWhiteSpace(uniqueId))
                {
                    uniqueId = "{" + Guid.NewGuid().ToString() + "}";
                    worksheet.UniqueId = uniqueId;
                    workbook.Save(workbookPath);
                    Console.WriteLine("Generated and saved a new UniqueId for the worksheet.");
                }

                // Prepare audit message.
                string auditMessage = $"[{DateTime.UtcNow:O}] Workbook: '{Path.GetFileName(workbookPath)}', " +
                                      $"Worksheet: '{worksheet.Name}', UniqueId: '{uniqueId}', TabId: {tabId}";

                // Output to console.
                Console.WriteLine(auditMessage);

                // Append to audit log.
                AppendToAuditLog(auditMessage);
            }
            catch (Exception ex)
            {
                string errorMsg = $"[{DateTime.UtcNow:O}] ERROR: {ex.GetType().Name} - {ex.Message}";
                Console.Error.WriteLine(errorMsg);
                AppendToAuditLog(errorMsg);
            }
        }

        /// <summary>
        /// Creates a simple workbook with one worksheet and saves it to the specified path.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Sheet1";
            ws.Cells["A1"].PutValue("Sample data");
            // Assign a UniqueId so that the property exists for later retrieval.
            ws.UniqueId = "{" + Guid.NewGuid().ToString() + "}";
            wb.Save(path);
        }

        /// <summary>
        /// Appends a line to the audit log file, creating the file if it does not exist.
        /// </summary>
        private static void AppendToAuditLog(string line)
        {
            try
            {
                File.AppendAllText(AuditLogPath, line + Environment.NewLine);
            }
            catch (Exception logEx)
            {
                // If logging fails, write to console but do not rethrow to avoid masking the original error.
                Console.Error.WriteLine($"Failed to write to audit log: {logEx.GetType().Name} - {logEx.Message}");
            }
        }
    }
}