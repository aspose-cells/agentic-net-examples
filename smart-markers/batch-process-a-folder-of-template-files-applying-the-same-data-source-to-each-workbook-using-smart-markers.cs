// Title: C# batch processing of Excel .xlsx templates with a shared smart‑marker data source using Aspose.Cells
// Common Searches: how to use Aspose.Cells WorkbookDesigner to apply the same DataTable to multiple Excel templates in C# | batch process a folder of .xlsx files with smart markers using Aspose.Cells console application | C# code to load all Excel templates from a directory and populate smart markers from one DataTable | Aspose.Cells smart marker processing for multiple workbooks with a single data source | automate Excel template generation with smart markers and shared data in C#
// Tags: batch smart marker processing Aspose.Cells | WorkbookDesigner shared DataTable | process multiple .xlsx templates C# | apply smart markers to directory of workbooks | automated Excel template generation Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerBatchProcessor
{
    // The console program validates input arguments, scans a specified folder for .xlsx template files, loads each workbook, creates a WorkbookDesigner, assigns one DataTable named "Data" as the smart‑marker source, processes all smart markers, and saves the populated workbooks to an output directory (defaulting to a "Processed" subfolder). Errors for individual files are caught and reported, and a final completion message is displayed.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the folder containing template workbooks (required).
        /// args[1] - Path to the folder where processed workbooks will be saved (optional, defaults to "Processed" subfolder).
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0 || string.IsNullOrWhiteSpace(args[0]))
            {
                Console.WriteLine("Usage: SmartMarkerBatchProcessor <TemplateFolderPath> [OutputFolderPath]");
                return;
            }

            string templateFolder = args[0];
            string outputFolder = args.Length > 1 && !string.IsNullOrWhiteSpace(args[1])
                ? args[1]
                : Path.Combine(templateFolder, "Processed");

            if (!Directory.Exists(templateFolder))
            {
                Console.WriteLine($"Error: Template folder does not exist: {templateFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Prepare a single data source that will be applied to every workbook
            DataTable dataSource = BuildSampleDataTable();

            // Enumerate all Excel files in the template folder (non‑recursive)
            string[] templateFiles = Directory.GetFiles(templateFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (templateFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in folder: {templateFolder}");
                return;
            }

            Console.WriteLine($"Found {templateFiles.Length} template file(s). Processing...");

            foreach (string templatePath in templateFiles)
            {
                string fileName = Path.GetFileName(templatePath);
                string outputPath = Path.Combine(outputFolder, fileName);

                try
                {
                    // Load the template workbook
                    Workbook workbook = new Workbook(templatePath);

                    // Create a WorkbookDesigner for smart marker processing
                    WorkbookDesigner designer = new WorkbookDesigner(workbook);

                    // Assign the data source. The name "Data" can be referenced in smart markers as &=$Data.ColumnName
                    designer.SetDataSource("Data", dataSource);

                    // Optional: If the template uses a variables worksheet, you can set its name here
                    // designer.VariablesWorksheetName = "Variables";

                    // Process all smart markers in the workbook
                    designer.Process();

                    // Save the processed workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Processed and saved: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{fileName}'. Exception: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <summary>
        /// Builds a sample DataTable that mimics a typical data source.
        /// Adjust column names and data as needed for your actual templates.
        /// </summary>
        /// <returns>A populated DataTable.</returns>
        private static DataTable BuildSampleDataTable()
        {
            DataTable table = new DataTable("Data");

            // Define columns
            table.Columns.Add("Product", typeof(string));
            table.Columns.Add("Category", typeof(string));
            table.Columns.Add("Price", typeof(double));
            table.Columns.Add("Quantity", typeof(int));
            table.Columns.Add("InStock", typeof(bool));

            // Add rows
            table.Rows.Add("Apple", "Fruit", 1.20, 150, true);
            table.Rows.Add("Banana", "Fruit", 0.80, 200, true);
            table.Rows.Add("Carrot", "Vegetable", 0.60, 120, true);
            table.Rows.Add("Detergent", "Household", 3.50, 80, false);
            table.Rows.Add("Eggs", "Dairy", 2.10, 60, true);

            return table;
        }
    }
}
