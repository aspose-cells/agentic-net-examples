using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerStreamingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the template workbook (containing smart markers) and the output file.
            // Adjust these paths as needed for your environment.
            string templatePath = "SmartMarkerTemplate.xlsx";
            string outputPath = "SmartMarkerProcessed.xlsx";

            // Verify that the template file exists.
            if (!System.IO.File.Exists(templatePath))
            {
                Console.WriteLine($"Template file not found: {templatePath}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Configure LoadOptions for memory‑optimized (streaming) loading.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    // Prefer streaming and minimal memory consumption.
                    MemorySetting = MemorySetting.MemoryPreference
                };

                // Load the workbook using the streaming‑friendly options.
                Workbook workbook = new Workbook(templatePath, loadOptions);
                Console.WriteLine($"Workbook loaded. Worksheets count: {workbook.Worksheets.Count}");

                // -----------------------------------------------------------------
                // 2. Prepare a data source.
                //    In a real scenario this could be a huge DataReader, a database
                //    query, or a CSV file read on‑the‑fly. For demonstration we use a
                //    DataTable with a moderate amount of rows.
                // -----------------------------------------------------------------
                DataTable employeeTable = CreateSampleEmployeeTable();
                Console.WriteLine($"Data source prepared. Rows: {employeeTable.Rows.Count}");

                // -----------------------------------------------------------------
                // 3. Initialise WorkbookDesigner and bind the data source.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(employeeTable);
                // Optional: calculate formulas after processing.
                designer.CalculateFormula = true;

                // -----------------------------------------------------------------
                // 4. Process smart markers sheet‑by‑sheet.
                //    The overload Process(int sheetIndex, bool isPreserved) works on a
                //    single worksheet, allowing the engine to release memory for
                //    other sheets after each iteration.
                // -----------------------------------------------------------------
                for (int sheetIdx = 0; sheetIdx < workbook.Worksheets.Count; sheetIdx++)
                {
                    Console.WriteLine($"Processing sheet {sheetIdx} - \"{workbook.Worksheets[sheetIdx].Name}\" ...");
                    designer.Process(sheetIdx, true); // true = preserve unrecognized markers
                    Console.WriteLine($"Sheet {sheetIdx} processed.");
                }

                // -----------------------------------------------------------------
                // 5. Save the processed workbook.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a sample DataTable representing employee data.
        /// Replace this method with your actual streaming data source logic.
        /// </summary>
        private static DataTable CreateSampleEmployeeTable()
        {
            DataTable dt = new DataTable("Employees");
            dt.Columns.Add("EmployeeID", typeof(int));
            dt.Columns.Add("FirstName", typeof(string));
            dt.Columns.Add("LastName", typeof(string));
            dt.Columns.Add("Department", typeof(string));
            dt.Columns.Add("Salary", typeof(decimal));

            // Populate with sample rows. In production you would stream rows
            // from a database or file instead of loading everything at once.
            for (int i = 1; i <= 5000; i++)
            {
                dt.Rows.Add(i, $"First{i}", $"Last{i}", $"Dept{(i % 5) + 1}", 30000 + (i * 10));
            }

            return dt;
        }
    }
}