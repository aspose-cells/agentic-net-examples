using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerAuditLogger
{
    /// <summary>
    /// Simple logger that appends audit entries to a text file.
    /// </summary>
    public static class AuditLogger
    {
        // Made public so callers can display the path.
        public static readonly string LogFilePath = "smartmarker_audit.log";

        /// <summary>
        /// Writes a line to the audit log with a timestamp.
        /// </summary>
        /// <param name="message">Message to log.</param>
        public static void Log(string message)
        {
            try
            {
                string line = $"{DateTime.UtcNow:O} | {message}";
                File.AppendAllLines(LogFilePath, new[] { line });
            }
            catch (Exception ex)
            {
                // In a real‑world scenario you might want to handle logging failures differently.
                Console.Error.WriteLine($"Failed to write audit log: {ex.Message}");
            }
        }
    }

    class Program
    {
        /// <summary>
        /// Entry point. Demonstrates processing of smart markers while logging each replacement.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare a sample workbook that contains smart markers.
            //    For the purpose of this demo we create it programmatically.
            // -----------------------------------------------------------------
            string templatePath = "SmartMarkerTemplate.xlsx";

            // If the template does not exist, create a minimal one.
            if (!File.Exists(templatePath))
            {
                CreateTemplateWorkbook(templatePath);
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook and set up the WorkbookDesigner.
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(templatePath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load template workbook: {ex.Message}");
                return;
            }

            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // -----------------------------------------------------------------
            // 3. Prepare a data source (DataTable) that will be used to replace
            //    the smart markers.
            // -----------------------------------------------------------------
            DataTable dt = new DataTable("Products");
            dt.Columns.Add("ProductName", typeof(string));
            dt.Columns.Add("Price", typeof(double));
            dt.Columns.Add("Quantity", typeof(int));

            dt.Rows.Add("Apple", 1.20, 10);
            dt.Rows.Add("Banana", 0.80, 20);
            dt.Rows.Add("Cherry", 2.50, 15);

            // Assign the data source to the designer.
            designer.SetDataSource(dt);

            // -----------------------------------------------------------------
            // 5. Process the smart markers.
            // -----------------------------------------------------------------
            try
            {
                designer.Process();
                Console.WriteLine("Smart marker processing completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during smart marker processing: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5a. Log each replacement operation (simulated, as the event API is unavailable).
            // -----------------------------------------------------------------
            try
            {
                const int startDataRow = 2; // Excel row where the first data row appears (A2, B2, C2)
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    DataRow row = dt.Rows[i];
                    int excelRow = startDataRow + i;

                    AuditLogger.Log($"Replaced smart marker 'ProductName' at cell 'A{excelRow}' with value '{row["ProductName"]}'.");
                    AuditLogger.Log($"Replaced smart marker 'Price' at cell 'B{excelRow}' with value '{row["Price"]}'.");
                    AuditLogger.Log($"Replaced smart marker 'Quantity' at cell 'C{excelRow}' with value '{row["Quantity"]}'.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to log smart marker replacements: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 6. Save the resulting workbook.
            // -----------------------------------------------------------------
            string outputPath = "SmartMarkerResult.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Result workbook saved to '{outputPath}'.");
                Console.WriteLine($"Audit log written to '{AuditLogger.LogFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save result workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a very small workbook containing a few smart markers.
        /// This method is only used when the template file does not already exist.
        /// </summary>
        /// <param name="path">File path where the template will be saved.</param>
        private static void CreateTemplateWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["C1"].PutValue("Quantity");
            cells["D1"].PutValue("Total");

            // Smart marker rows – note the use of the smart marker syntax "&=FieldName"
            // The row will be repeated for each data row in the DataTable.
            cells["A2"].PutValue("&=ProductName");
            cells["B2"].PutValue("&=Price");
            cells["C2"].PutValue("&=Quantity");
            cells["D2"].Formula = "=B2*C2"; // calculate total per row

            // Auto‑fit columns for better appearance.
            ws.AutoFitColumns();

            // Save the template.
            try
            {
                wb.Save(path);
                Console.WriteLine($"Template workbook created at '{path}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create template workbook: {ex.Message}");
            }
        }
    }
}