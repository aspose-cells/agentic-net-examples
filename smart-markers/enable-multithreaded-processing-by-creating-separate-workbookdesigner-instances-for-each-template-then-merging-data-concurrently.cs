// Title: Process multiple Excel templates concurrently with separate WorkbookDesigner instances and merge them using Aspose.Cells for .NET (C#)
// Common Searches: C# example for parallel processing of Excel templates with Aspose.Cells WorkbookDesigner | merge multiple workbooks after async smart marker processing in Aspose.Cells | thread‑safe way to use WorkbookDesigner for each Excel template in .NET | using Task.WhenAll to generate a merged Excel file from smart markers | Aspose.Cells multithreaded smart marker population and workbook merging tutorial
// Tags: parallel WorkbookDesigner processing C# | async smart marker population Aspose.Cells | merge processed workbooks Aspose.Cells | thread‑safe Excel template generation .NET | multithreaded workbook merging Aspose.Cells

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace MultiThreadedWorkbookDesignerDemo
{
    // The sample creates simple Excel templates with smart markers, builds a DataTable as a shared data source, processes each template on its own Task using a distinct WorkbookDesigner instance, and finally merges all resulting worksheets into a single workbook saved as MergedResult.xlsx.
    class Program
    {
        // Entry point
        static async Task Main(string[] args)
        {
            // License handling (if you have a license file, uncomment the following lines)
            // var license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Define template files (in a real scenario these would already exist)
            string[] templateFiles = { "Template1.xlsx", "Template2.xlsx", "Template3.xlsx" };

            // Ensure templates are present – create simple ones if they are missing
            EnsureTemplatesExist(templateFiles);

            // Prepare a common data source (you could also have different data per template)
            DataTable dataSource = CreateSampleDataTable();

            // Process each template in its own task
            List<Task<Workbook>> processingTasks = new List<Task<Workbook>>();
            foreach (string templatePath in templateFiles)
            {
                processingTasks.Add(Task.Run(() => ProcessTemplate(templatePath, dataSource)));
            }

            // Wait for all processing to finish
            Workbook[] processedWorkbooks;
            try
            {
                processedWorkbooks = await Task.WhenAll(processingTasks);
            }
            catch (AggregateException aggEx)
            {
                Console.WriteLine("One or more errors occurred during processing:");
                foreach (var ex in aggEx.InnerExceptions)
                {
                    Console.WriteLine($" - {ex.GetType().Name}: {ex.Message}");
                }
                return;
            }

            // Merge all processed workbooks into a single workbook
            Workbook finalWorkbook = new Workbook();
            // Remove the default empty sheet that Aspose.Cells creates
            finalWorkbook.Worksheets.Clear();

            try
            {
                foreach (Workbook wb in processedWorkbooks)
                {
                    // Copy each worksheet from the processed workbook into the final workbook
                    foreach (Worksheet ws in wb.Worksheets)
                    {
                        // AddCopy(string) copies a worksheet by name and makes the name unique automatically
                        finalWorkbook.Worksheets.AddCopy(ws.Name);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook merging: {ex.Message}");
                return;
            }

            // Save the merged result
            string outputPath = "MergedResult.xlsx";
            try
            {
                finalWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save merged workbook: {ex.Message}");
            }
        }

        // Creates a simple data table used as the data source for smart markers
        private static DataTable CreateSampleDataTable()
        {
            DataTable dt = new DataTable("People");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Age", typeof(int));
            dt.Columns.Add("City", typeof(string));

            dt.Rows.Add("John Doe", 30, "New York");
            dt.Rows.Add("Jane Smith", 28, "London");
            dt.Rows.Add("Carlos Ruiz", 35, "Madrid");

            return dt;
        }

        // Processes a single template file using its own WorkbookDesigner instance
        private static Workbook ProcessTemplate(string templatePath, DataTable dataSource)
        {
            try
            {
                // Verify that the template file exists
                if (!File.Exists(templatePath))
                {
                    throw new FileNotFoundException($"Template file not found: {templatePath}");
                }

                // Load the template workbook
                Workbook wb = new Workbook(templatePath);

                // Create a WorkbookDesigner for this workbook
                WorkbookDesigner designer = new WorkbookDesigner(wb);

                // Bind the data source (using the table name as the smart marker prefix)
                designer.SetDataSource(dataSource);

                // Process smart markers; preserve unrecognized markers (false) is typical
                designer.Process(false);

                // Optionally calculate formulas after processing
                designer.CalculateFormula = true;
                wb.CalculateFormula();

                Console.WriteLine($"Successfully processed template '{Path.GetFileName(templatePath)}' on thread {Task.CurrentId}.");

                return wb;
            }
            catch (Exception ex)
            {
                // Re‑throw with context so the caller can see which file failed
                throw new InvalidOperationException($"Error processing template '{templatePath}': {ex.Message}", ex);
            }
        }

        // Ensures that each template file exists; if not, creates a minimal workbook with a smart marker
        private static void EnsureTemplatesExist(string[] templatePaths)
        {
            foreach (string path in templatePaths)
            {
                if (!File.Exists(path))
                {
                    CreateSampleTemplate(path);
                    Console.WriteLine($"Created sample template '{path}'.");
                }
            }
        }

        // Creates a simple workbook containing a smart marker that matches the data source table name ("People")
        private static void CreateSampleTemplate(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Header row
            ws.Cells["A1"].PutValue("Name");
            ws.Cells["B1"].PutValue("Age");
            ws.Cells["C1"].PutValue("City");

            // Smart marker row – note the '&=' prefix for smart markers
            ws.Cells["A2"].PutValue("&=People.Name");
            ws.Cells["B2"].PutValue("&=People.Age");
            ws.Cells["C2"].PutValue("&=People.City");

            // Save the template
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
