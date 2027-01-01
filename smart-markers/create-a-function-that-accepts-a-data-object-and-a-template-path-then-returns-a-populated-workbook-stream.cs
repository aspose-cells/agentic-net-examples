// Title: C# function to populate an Excel template with smart markers from various data sources and return a XLSX MemoryStream using Aspose.Cells
// Common Searches: how to use WorkbookDesigner to fill an Excel smart‑marker template from a DataSet in C# | populate an Aspose.Cells template with a List<T> and retrieve the result as a MemoryStream | binding a dictionary to smart markers in an Excel file using Aspose.Cells C# | validate template file path before processing smart markers with Aspose.Cells | convert a populated Excel workbook to a stream without writing to disk using Aspose.Cells
// Tags: WorkbookDesigner data source binding Aspose.Cells | populate Excel smart markers from IList C# | return populated workbook as MemoryStream Aspose | template path validation Aspose.Cells | process smart markers with DataView C#

using System;
using System.Data;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsTemplateProcessor
{
    // The PopulateWorkbook method checks the template path, loads the Excel file into a WorkbookDesigner, automatically binds the supplied data source (DataSet, DataTable, DataView, IList, IDictionary, or any object) to smart markers, processes the markers, saves the populated workbook to a MemoryStream in XLSX format, resets the stream position, and returns it while handling errors with clear exceptions.
    class Program
    {
        /// <param name="dataSource">An object that can be used as a data source (DataSet, DataTable, DataView, IList, etc.).</param>
        /// <param name="templatePath">Full path to the Excel template file that contains smart markers.</param>
        /// <returns>A MemoryStream containing the populated workbook in XLSX format.</returns>
        public static MemoryStream PopulateWorkbook(object dataSource, string templatePath)
        {
            if (string.IsNullOrWhiteSpace(templatePath))
                throw new ArgumentException("Template path must be a non‑empty string.", nameof(templatePath));

            if (!File.Exists(templatePath))
                throw new FileNotFoundException("Template file not found.", templatePath);

            try
            {
                // Load the template workbook into a designer
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = new Workbook(templatePath)
                };

                // Bind the data source based on its runtime type
                switch (dataSource)
                {
                    case DataSet ds:
                        designer.SetDataSource(ds);
                        break;

                    case DataTable dt:
                        designer.SetDataSource(dt);
                        break;

                    case DataView dv:
                        designer.SetDataSource(dv);
                        break;

                    case IList list when list.Count > 0:
                        // Use the type name of the first element as the binding name
                        string name = list[0].GetType().Name;
                        designer.SetDataSource(name, list);
                        break;

                    case IDictionary dict:
                        // Bind each dictionary entry as a separate variable
                        foreach (DictionaryEntry entry in dict)
                        {
                            designer.SetDataSource(entry.Key.ToString(), entry.Value);
                        }
                        break;

                    default:
                        // Bind as a single variable with a generic name
                        designer.SetDataSource("DataObject", dataSource);
                        break;
                }

                // Process smart markers
                designer.Process();

                // Save the populated workbook into a memory stream
                MemoryStream resultStream = new MemoryStream();
                designer.Workbook.Save(resultStream, SaveFormat.Xlsx);
                resultStream.Position = 0; // Reset for reading by the caller
                return resultStream;
            }
            catch (Exception ex)
            {
                // Wrap and rethrow to preserve stack trace while providing context
                throw new InvalidOperationException("Failed to populate workbook.", ex);
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Step 1: Create a simple template workbook with smart markers.
                // -----------------------------------------------------------------
                string templatePath = Path.Combine(Path.GetTempPath(), "TemplateWithSmartMarkers.xlsx");
                CreateSampleTemplate(templatePath);

                // -----------------------------------------------------------------
                // Step 2: Prepare a data source (DataSet with one DataTable).
                // -----------------------------------------------------------------
                DataSet ds = new DataSet();
                DataTable dt = new DataTable("Employees");
                dt.Columns.Add("Name", typeof(string));
                dt.Columns.Add("Age", typeof(int));
                dt.Columns.Add("Department", typeof(string));

                dt.Rows.Add("Alice", 30, "HR");
                dt.Rows.Add("Bob", 45, "Finance");
                dt.Rows.Add("Charlie", 28, "IT");

                ds.Tables.Add(dt);

                // -----------------------------------------------------------------
                // Step 3: Populate the template using the function.
                // -----------------------------------------------------------------
                using (MemoryStream populatedStream = PopulateWorkbook(ds, templatePath))
                {
                    // Save the result to a file for verification
                    string outputPath = Path.Combine(Environment.CurrentDirectory, "PopulatedResult.xlsx");
                    using (FileStream file = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                    {
                        populatedStream.CopyTo(file);
                    }

                    Console.WriteLine($"Populated workbook saved to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the template will be saved.</param>
        private static void CreateSampleTemplate(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Header row
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Age");
                cells["C1"].PutValue("Department");

                // Data row with smart markers (using the table name "Employees")
                cells["A2"].PutValue("&Employees.Name");
                cells["B2"].PutValue("&Employees.Age");
                cells["C2"].PutValue("&Employees.Department");

                // Save the template
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Failed to create sample template.", ex);
            }
        }
    }
}
