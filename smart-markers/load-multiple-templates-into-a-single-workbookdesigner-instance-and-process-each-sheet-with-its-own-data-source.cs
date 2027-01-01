// Title: Combine multiple Excel template files into a single workbook and apply smart markers per worksheet using WorkbookDesigner in Aspose.Cells for .NET (C#)
// Common Searches: how to load several Excel templates into one WorkbookDesigner and bind a different DataTable to each sheet in C# | Aspose.Cells merge template workbooks and process smart markers with separate data sources per worksheet | C# copy worksheets from multiple template files into a master workbook before applying WorkbookDesigner | process smart markers on each worksheet after merging Excel templates using Aspose.Cells | using WorkbookDesigner to handle multiple templates and distinct DataTable bindings in .NET
// Tags: merge Excel templates with Aspose.Cells WorkbookDesigner | bind DataTable to worksheet smart markers Aspose.Cells | process per‑sheet data sources using WorkbookDesigner C# | copy worksheets between workbooks Aspose.Cells | save merged workbook as Xlsx Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace WorkbookDesignerMultipleTemplates
{
    // The example loads three Excel template files, copies their worksheets into a master workbook, creates a WorkbookDesigner for the combined workbook, and then iterates each worksheet. For each sheet it clears previous bindings, sets a specific DataTable (sales, inventory, or employee) as the "Data" source, processes smart markers, and finally saves the merged result as MergedResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Template file names (place the files beside the executable or use full paths)
            string[] templateFiles = { "Template1.xlsx", "Template2.xlsx", "Template3.xlsx" };

            // Corresponding data sources for each template sheet
            DataTable[] dataSources = { GetSalesData(), GetInventoryData(), GetEmployeeData() };

            if (templateFiles.Length != dataSources.Length)
            {
                Console.WriteLine("The number of templates must match the number of data sources.");
                return;
            }

            try
            {
                // Verify the first template exists before loading
                if (!File.Exists(templateFiles[0]))
                {
                    Console.WriteLine($"Template file not found: {templateFiles[0]}");
                    return;
                }

                // Load the first template as the master workbook
                Workbook masterWorkbook = new Workbook(templateFiles[0]);

                // Append remaining templates
                for (int i = 1; i < templateFiles.Length; i++)
                {
                    if (!File.Exists(templateFiles[i]))
                    {
                        Console.WriteLine($"Template file not found: {templateFiles[i]}");
                        continue; // Skip missing files
                    }

                    try
                    {
                        Workbook tempWorkbook = new Workbook(templateFiles[i]);

                        // Copy each worksheet from the temporary workbook into the master workbook
                        foreach (Worksheet ws in tempWorkbook.Worksheets)
                        {
                            // AddCopy expects the source sheet name in this API version
                            masterWorkbook.Worksheets.AddCopy(ws.Name);
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error loading template '{templateFiles[i]}': {ex.Message}");
                    }
                }

                // Create a WorkbookDesigner for the merged workbook
                WorkbookDesigner designer = new WorkbookDesigner(masterWorkbook);

                // Process each worksheet with its corresponding data source
                for (int sheetIndex = 0; sheetIndex < masterWorkbook.Worksheets.Count; sheetIndex++)
                {
                    // Ensure we have a data source for this sheet
                    if (sheetIndex >= dataSources.Length)
                    {
                        Console.WriteLine("No data source available for sheet index " + sheetIndex);
                        break;
                    }

                    try
                    {
                        designer.ClearDataSource();                         // Remove previous bindings
                        designer.SetDataSource("Data", dataSources[sheetIndex]); // Bind current data
                        designer.Process(true);                             // Process smart markers
                        Console.WriteLine($"Processed sheet '{masterWorkbook.Worksheets[sheetIndex].Name}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing sheet '{masterWorkbook.Worksheets[sheetIndex].Name}': {ex.Message}");
                    }
                }

                // Save the final merged workbook
                string outputPath = "MergedResult.xlsx";
                masterWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Sample data source for a sales report.
        private static DataTable GetSalesData()
        {
            DataTable dt = new DataTable("Data");
            dt.Columns.Add("Product", typeof(string));
            dt.Columns.Add("Quantity", typeof(int));
            dt.Columns.Add("Price", typeof(double));

            dt.Rows.Add("Apple", 120, 0.5);
            dt.Rows.Add("Banana", 85, 0.3);
            dt.Rows.Add("Cherry", 60, 1.2);
            return dt;
        }

        // Sample data source for an inventory report.
        private static DataTable GetInventoryData()
        {
            DataTable dt = new DataTable("Data");
            dt.Columns.Add("ItemID", typeof(string));
            dt.Columns.Add("Location", typeof(string));
            dt.Columns.Add("Stock", typeof(int));

            dt.Rows.Add("I001", "Warehouse A", 250);
            dt.Rows.Add("I002", "Warehouse B", 180);
            dt.Rows.Add("I003", "Warehouse C", 95);
            return dt;
        }

        // Sample data source for an employee directory.
        private static DataTable GetEmployeeData()
        {
            DataTable dt = new DataTable("Data");
            dt.Columns.Add("FirstName", typeof(string));
            dt.Columns.Add("LastName", typeof(string));
            dt.Columns.Add("Department", typeof(string));

            dt.Rows.Add("John", "Doe", "Finance");
            dt.Rows.Add("Jane", "Smith", "HR");
            dt.Rows.Add("Emily", "Johnson", "IT");
            return dt;
        }
    }
}
