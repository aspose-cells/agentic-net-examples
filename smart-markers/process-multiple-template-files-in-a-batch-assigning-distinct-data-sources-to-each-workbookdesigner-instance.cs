// Title: How to batch process Excel template files with different data sources using Aspose.Cells WorkbookDesigner in C#
// Common Searches: c# batch process multiple Excel templates with Aspose.Cells WorkbookDesigner and smart markers | assign a DataTable, List or JSON as data source to WorkbookDesigner for each template file | process smart markers in a folder of .xlsx templates using Aspose.Cells and save the results | load Excel templates from a directory and set a JSON data source for specific templates with Aspose.Cells | use Aspose.Cells WorkbookDesigner to generate workbooks from templates based on file name in C#
// Tags: batch workbookdesigner processing with Aspose.Cells | excel template smart markers batch generation | set json datasource for WorkbookDesigner | assign datatable to WorkbookDesigner per template | process multiple xlsx templates using Aspose.Cells | c# generate workbooks from templates with varied data sources

using System;
using System.IO;
using System.Data;
using System.Collections.Generic;
using Aspose.Cells;

namespace BatchWorkbookDesigner
{
    // The C# program scans a "Templates" folder for .xlsx files, loads each workbook, creates a WorkbookDesigner instance, selects a data source (DataTable, List<Product>, JSON string, or generic DataSet) based on the template name, processes smart markers while preserving unknown markers, and saves the populated workbook to an "Output" folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Define directories
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string templatesDir = Path.Combine(baseDir, "Templates");
            string outputDir = Path.Combine(baseDir, "Output");

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            // Get all .xlsx template files
            string[] templateFiles;
            try
            {
                if (!Directory.Exists(templatesDir))
                {
                    Console.Error.WriteLine($"Templates directory not found: {templatesDir}");
                    return;
                }

                templateFiles = Directory.GetFiles(templatesDir, "*.xlsx");
                if (templateFiles.Length == 0)
                {
                    Console.Error.WriteLine($"No .xlsx files found in {templatesDir}");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error accessing templates directory: {ex.Message}");
                return;
            }

            foreach (string templatePath in templateFiles)
            {
                try
                {
                    Console.WriteLine($"Processing template: {Path.GetFileName(templatePath)}");

                    // Load the template workbook
                    Workbook templateWorkbook = new Workbook(templatePath);

                    // Create a WorkbookDesigner instance
                    WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

                    // Determine data source based on file name
                    string fileName = Path.GetFileNameWithoutExtension(templatePath).ToLowerInvariant();

                    if (fileName.Contains("customers"))
                    {
                        DataTable customersTable = CreateCustomersDataTable();
                        designer.SetDataSource(customersTable);
                    }
                    else if (fileName.Contains("products"))
                    {
                        List<Product> products = CreateProductsList();
                        designer.SetDataSource("Products", products);
                    }
                    else if (fileName.Contains("sales"))
                    {
                        string json = CreateSalesJson();
                        designer.SetJsonDataSource("SalesData", json);
                    }
                    else
                    {
                        // Default generic data source
                        DataSet ds = CreateGenericDataSet();
                        designer.SetDataSource(ds);
                    }

                    // Process smart markers, preserve unrecognized markers
                    designer.Process(true);

                    // Save the processed workbook
                    string outputPath = Path.Combine(outputDir, Path.GetFileName(templatePath));
                    designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Saved processed workbook to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to process {templatePath}: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        // Helper method to create a DataTable for customers
        private static DataTable CreateCustomersDataTable()
        {
            DataTable dt = new DataTable("Customers");
            dt.Columns.Add("CustomerID", typeof(int));
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Country", typeof(string));

            dt.Rows.Add(1, "Alice", "USA");
            dt.Rows.Add(2, "Bob", "UK");
            dt.Rows.Add(3, "Charlie", "Canada");
            return dt;
        }

        // Helper method to create a list of Product objects
        private static List<Product> CreateProductsList()
        {
            return new List<Product>
            {
                new Product { Id = 101, Name = "Laptop", Price = 1200.00 },
                new Product { Id = 102, Name = "Smartphone", Price = 799.99 },
                new Product { Id = 103, Name = "Tablet", Price = 450.50 }
            };
        }

        // Helper method to create a JSON string for sales data
        private static string CreateSalesJson()
        {
            // Simple JSON representing an array of sales records
            return @"
            [
                { ""Region"": ""North"", ""Amount"": 15000 },
                { ""Region"": ""South"", ""Amount"": 12000 },
                { ""Region"": ""East"", ""Amount"": 17000 },
                { ""Region"": ""West"", ""Amount"": 13000 }
            ]";
        }

        // Helper method to create a generic DataSet with two tables
        private static DataSet CreateGenericDataSet()
        {
            DataSet ds = new DataSet();

            DataTable dt1 = new DataTable("Table1");
            dt1.Columns.Add("Key", typeof(string));
            dt1.Columns.Add("Value", typeof(string));
            dt1.Rows.Add("A", "Alpha");
            dt1.Rows.Add("B", "Beta");
            ds.Tables.Add(dt1);

            DataTable dt2 = new DataTable("Table2");
            dt2.Columns.Add("Id", typeof(int));
            dt2.Columns.Add("Description", typeof(string));
            dt2.Rows.Add(1, "First");
            dt2.Rows.Add(2, "Second");
            ds.Tables.Add(dt2);

            return ds;
        }
    }

    // Simple POCO class for product data source
    public class Product
    {
        public int Id { get; set; }
        public string Name { get; set; }
        public double Price { get; set; }
    }
}
