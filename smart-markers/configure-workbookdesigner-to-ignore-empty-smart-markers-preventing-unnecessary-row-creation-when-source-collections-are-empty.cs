// Title: How to configure Aspose.Cells WorkbookDesigner in C# to skip empty smart marker collections and avoid extra rows
// Common Searches: Aspose.Cells C# WorkbookDesigner ignore empty smart marker collection | prevent placeholder rows when processing smart markers with Aspose.Cells | WorkbookDesigner.Process(false) usage example for empty datasets | skip generating rows for empty tables in Aspose.Cells smart markers | C# example of handling empty smart markers in Excel template with Aspose.Cells
// Tags: WorkbookDesigner ignore empty collections | Aspose.Cells Process false smart markers | skip placeholder rows Aspose.Cells | smart markers empty dataset handling C# | Excel template processing Aspose.Cells C#

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace WorkbookDesignerIgnoreEmptySmartMarkersDemo
{
    // The sample loads an Excel template, binds a DataSet containing a populated table and an empty table to a WorkbookDesigner, calls designer.Process(false) to suppress placeholder rows for the empty collection, and saves the result, demonstrating how to prevent extra rows from being created by empty smart markers.
    class Program
    {
        static void Main(string[] args)
        {
            const string templatePath = "Template.xlsx";
            const string resultPath = "Result.xlsx";

            // Verify that the template file exists.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file \"{templatePath}\" not found.");
                return;
            }

            try
            {
                // 1. Load the template workbook that contains smart markers.
                Workbook templateWorkbook = new Workbook(templatePath);

                // 2. Create a WorkbookDesigner and assign the loaded workbook.
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = templateWorkbook
                };

                // 3. Prepare data sources.
                DataSet dataSet = new DataSet();

                // Populated table
                DataTable populatedTable = new DataTable("Products");
                populatedTable.Columns.Add("Name", typeof(string));
                populatedTable.Columns.Add("Price", typeof(double));
                populatedTable.Rows.Add("Apple", 1.20);
                populatedTable.Rows.Add("Banana", 0.80);
                dataSet.Tables.Add(populatedTable);

                // Empty table – this collection has no rows.
                DataTable emptyTable = new DataTable("EmptyCollection");
                emptyTable.Columns.Add("Dummy", typeof(string));
                // No rows are added.
                dataSet.Tables.Add(emptyTable);

                // 4. Bind the data source to the designer.
                designer.SetDataSource(dataSet);

                // 5. Process the smart markers.
                // Passing false ensures that placeholder rows for empty collections are not created.
                designer.Process(false);

                // 6. Save the processed workbook.
                designer.Workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Output saved to \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
