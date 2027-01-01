// Title: Batch generate Excel reports from multiple .xlsx templates using master‑detail smart markers with Aspose.Cells for .NET (C#)
// Common Searches: C# iterate over a folder of Excel templates and apply the same smart markers with Aspose.Cells | how to generate master‑detail reports from multiple .xlsx files using WorkbookDesigner | batch processing Excel templates using Aspose.Cells smart markers in .NET | apply identical master‑detail smart markers to several workbooks programmatically | Aspose.Cells generate reports for each template in a directory
// Tags: batch Excel template processing Aspose.Cells | master-detail data binding smart markers | WorkbookDesigner generate reports C# | process multiple .xlsx workbooks Aspose.Cells | smart markers with DataSet relation

using System;
using System.IO;
using System.Data;
using Aspose.Cells;

namespace BatchSmartMarkerReport
{
    // The example scans a "Templates" folder for all .xlsx files, loads each workbook, creates a WorkbookDesigner, builds a master‑detail DataSet (Orders and OrderDetails with a relation), binds the DataSet to the designer, processes the smart markers in each template, and saves the populated workbook to a "Reports" folder with a "_Report.xlsx" suffix, handling errors per file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration
            // -----------------------------------------------------------------
            // Folder that contains the template workbooks (must be .xlsx files)
            string templatesFolder = Path.Combine(Environment.CurrentDirectory, "Templates");
            // Folder where generated reports will be saved
            string outputFolder = Path.Combine(Environment.CurrentDirectory, "Reports");

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Verify templates folder exists
            if (!Directory.Exists(templatesFolder))
            {
                Console.WriteLine($"Templates folder not found: {templatesFolder}");
                return;
            }

            // Get all .xlsx files in the templates folder
            string[] templateFiles = Directory.GetFiles(templatesFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (templateFiles.Length == 0)
            {
                Console.WriteLine($"No template files (*.xlsx) found in {templatesFolder}");
                return;
            }

            Console.WriteLine($"Found {templateFiles.Length} template file(s). Processing...");

            // -----------------------------------------------------------------
            // Process each template
            // -----------------------------------------------------------------
            foreach (string templatePath in templateFiles)
            {
                try
                {
                    Console.WriteLine($"\nProcessing template: {Path.GetFileName(templatePath)}");

                    // Load the template workbook
                    Workbook templateWorkbook = new Workbook(templatePath);

                    // Create a WorkbookDesigner instance and assign the template workbook
                    WorkbookDesigner designer = new WorkbookDesigner
                    {
                        Workbook = templateWorkbook
                    };

                    // -----------------------------------------------------------------
                    // Build master‑detail data source (DataSet with relation)
                    // -----------------------------------------------------------------
                    DataSet ds = BuildMasterDetailDataSet();

                    // Bind the DataSet to the designer
                    designer.SetDataSource(ds);

                    // Optional: verify that the expected smart markers exist
                    string[] markers = designer.GetSmartMarkers();
                    Console.WriteLine("Detected smart markers:");
                    foreach (string m in markers)
                    {
                        Console.WriteLine($"  {m}");
                    }

                    // Process the smart markers – this populates the workbook with data
                    designer.Process();

                    // -----------------------------------------------------------------
                    // Save the generated report
                    // -----------------------------------------------------------------
                    string outputFileName = Path.GetFileNameWithoutExtension(templatePath) + "_Report.xlsx";
                    string outputPath = Path.Combine(outputFolder, outputFileName);
                    designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Report saved to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{Path.GetFileName(templatePath)}': {ex.Message}");
                }
            }

            Console.WriteLine("\nBatch processing completed.");
        }

        /// <returns>Populated DataSet ready for use with WorkbookDesigner.</returns>
        private static DataSet BuildMasterDetailDataSet()
        {
            DataSet ds = new DataSet("ReportData");

            // -------------------- Master Table: Orders --------------------
            DataTable orders = new DataTable("Orders");
            orders.Columns.Add("OrderID", typeof(int));
            orders.Columns.Add("OrderDate", typeof(DateTime));
            orders.Columns.Add("CustomerName", typeof(string));

            // Sample master rows
            orders.Rows.Add(1001, DateTime.Today.AddDays(-10), "Acme Corp");
            orders.Rows.Add(1002, DateTime.Today.AddDays(-5), "Globex Inc");
            orders.Rows.Add(1003, DateTime.Today.AddDays(-2), "Soylent Co");

            // -------------------- Detail Table: OrderDetails --------------------
            DataTable details = new DataTable("OrderDetails");
            details.Columns.Add("OrderID", typeof(int)); // foreign key
            details.Columns.Add("Product", typeof(string));
            details.Columns.Add("Quantity", typeof(int));
            details.Columns.Add("UnitPrice", typeof(decimal));

            // Sample detail rows (multiple rows per order)
            details.Rows.Add(1001, "Widget A", 10, 9.99m);
            details.Rows.Add(1001, "Widget B", 5, 19.95m);
            details.Rows.Add(1002, "Gadget X", 2, 99.50m);
            details.Rows.Add(1002, "Gadget Y", 1, 149.99m);
            details.Rows.Add(1003, "Doohickey", 7, 4.75m);
            details.Rows.Add(1003, "Thingamajig", 3, 14.30m);

            // Add tables to the DataSet
            ds.Tables.Add(orders);
            ds.Tables.Add(details);

            // Create relation between Orders (master) and OrderDetails (detail)
            DataRelation relation = new DataRelation(
                "Orders_OrderDetails",
                orders.Columns["OrderID"],
                details.Columns["OrderID"]);
            ds.Relations.Add(relation);

            return ds;
        }
    }
}
