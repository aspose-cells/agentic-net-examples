// Title: How to batch process multiple Excel templates with smart markers using Aspose.Cells Designer in C#
// Common Searches: c# load several Excel template files and fill smart markers with DataTable using Aspose.Cells | asp.net batch generate Excel reports from JSON and DataTable with WorkbookDesigner | process multiple workbook templates in a loop with Aspose.Cells smart markers C# | bind JSON data source to smart markers in Aspose.Cells Designer for each template | automate Excel template population for many files using Aspose.Cells batch processing
// Tags: batch workbook processing with WorkbookDesigner | smart marker data binding DataTable Aspose.Cells | JSON data source smart markers Aspose.Cells | populate multiple Excel templates C# Aspose.Cells | save processed workbooks Xlsx Aspose.Cells

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace BatchWorkbookProcessing
{
    // The example shows how to define a batch of template descriptors, load each Excel workbook, bind either a DataTable or a JSON string to the corresponding smart‑marker name via WorkbookDesigner, process the markers, and save the populated files, with error handling for missing templates and unsupported data sources.
    class Program
    {
        /// <summary>
        /// Holds information required for processing a single template.
        /// </summary>
        private class TemplateInfo
        {
            public string TemplatePath { get; set; }      // Full path to the template file
            public string OutputPath { get; set; }        // Full path where the result will be saved
            public string DataSourceName { get; set; }    // Name used in smart markers (e.g. &amp;=People.Name)
            public object DataSource { get; set; }        // Either a DataTable or a JSON string
        }

        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Define the batch – each entry describes a template and its data.
            // -----------------------------------------------------------------
            var batch = new List<TemplateInfo>
            {
                new TemplateInfo
                {
                    TemplatePath = Path.Combine("Templates", "Template1.xlsx"),
                    OutputPath   = Path.Combine("Results",  "Result1.xlsx"),
                    DataSourceName = "People",
                    DataSource = CreatePeopleDataTable()
                },
                new TemplateInfo
                {
                    TemplatePath = Path.Combine("Templates", "Template2.xlsx"),
                    OutputPath   = Path.Combine("Results",  "Result2.xlsx"),
                    DataSourceName = "Product",
                    DataSource = @"{""Name"":""Widget"",""Price"":19.99}"
                }
            };

            // Ensure the output directory exists
            Directory.CreateDirectory("Results");

            // -----------------------------------------------------------------
            // 2. Process each template in the batch.
            // -----------------------------------------------------------------
            foreach (var info in batch)
            {
                try
                {
                    Console.WriteLine($"Processing template: {info.TemplatePath}");

                    // Validate template existence
                    if (!File.Exists(info.TemplatePath))
                    {
                        throw new FileNotFoundException($"Template file not found: {info.TemplatePath}");
                    }

                    // Load the workbook template
                    Workbook workbook = new Workbook(info.TemplatePath);

                    // Initialise the designer with the loaded workbook
                    WorkbookDesigner designer = new WorkbookDesigner(workbook);

                    // Bind the appropriate data source
                    if (info.DataSource is DataTable dt)
                    {
                        // Bind a DataTable with a name that matches the smart markers
                        designer.SetDataSource(info.DataSourceName, dt);
                    }
                    else if (info.DataSource is string json)
                    {
                        // Bind a JSON string; the name can be null if the JSON represents a root object
                        designer.SetJsonDataSource(info.DataSourceName, json);
                    }
                    else
                    {
                        throw new InvalidOperationException("Unsupported data source type.");
                    }

                    // Process smart markers – this populates the workbook with data
                    designer.Process();

                    // Save the populated workbook
                    workbook.Save(info.OutputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Successfully saved: {info.OutputPath}");
                }
                catch (Exception ex)
                {
                    // Do not hide failures – report them clearly
                    Console.Error.WriteLine($"Error processing template '{info.TemplatePath}': {ex.Message}");
                    Console.Error.WriteLine(ex.StackTrace);
                }

                Console.WriteLine(); // Blank line for readability between items
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <summary>
        /// Creates a sample DataTable used as a data source for the first template.
        /// </summary>
        /// <returns>A populated DataTable with columns Name (string) and Age (int).</returns>
        private static DataTable CreatePeopleDataTable()
        {
            DataTable table = new DataTable("People");
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Age", typeof(int));

            table.Rows.Add("John Doe", 30);
            table.Rows.Add("Jane Smith", 28);
            table.Rows.Add("Bob Johnson", 45);

            return table;
        }
    }
}
