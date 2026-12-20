// Title: Generate an Excel report from Employee objects with nested Address using Aspose.Cells Smart Markers in C#
// Common Searches: how to export a list of Employee objects with address fields to Excel using Aspose.Cells C# | C# Aspose.Cells WorkbookDesigner bind nested object properties to spreadsheet template | populate Excel rows from a collection of objects that contain an Address class with Aspose.Cells | using Aspose.Cells Smart Markers to fill a template from a DataSet created from object hierarchy | step‑by‑step guide to generate XLSX from employees list with nested address data in C#
// Tags: Aspose.Cells smart markers data binding | C# WorkbookDesigner Excel generation | flatten object hierarchy to DataSet for smart markers | populate Excel template from nested object list | employee address export to XLSX using Aspose

using System;
using System.Collections.Generic;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerNestedObjectsDemo
{
    // Simple address class representing a nested object
    // The example defines Address and Employee classes, builds a List<Employee>, converts it into a DataTable inside a DataSet, creates an Excel workbook with Smart Marker placeholders (e.g., &=Employees.Name, &=Employees.Street), processes the markers with WorkbookDesigner, and saves the populated file as EmployeesReport.xlsx.
    public class Address
    {
        public string Street { get; set; } = string.Empty;
        public string City   { get; set; } = string.Empty;
        public string Zip    { get; set; } = string.Empty;
    }

    // Employee class containing a nested Address object
    public class Employee
    {
        public string  Name    { get; set; } = string.Empty;
        public Address Address { get; set; } = new Address();
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare sample data – a list of employees with addresses
                // ------------------------------------------------------------
                var employees = new List<Employee>
                {
                    new Employee
                    {
                        Name = "John Doe",
                        Address = new Address
                        {
                            Street = "123 Main St",
                            City   = "Springfield",
                            Zip    = "12345"
                        }
                    },
                    new Employee
                    {
                        Name = "Jane Smith",
                        Address = new Address
                        {
                            Street = "456 Oak Ave",
                            City   = "Riverdale",
                            Zip    = "67890"
                        }
                    },
                    new Employee
                    {
                        Name = "Bob Johnson",
                        Address = new Address
                        {
                            Street = "789 Pine Rd",
                            City   = "Greenville",
                            Zip    = "11223"
                        }
                    }
                };

                // ------------------------------------------------------------
                // 2. Convert the list to a DataSet (required by older WorkbookDesigner API)
                // ------------------------------------------------------------
                var dataTable = new DataTable("Employees");
                dataTable.Columns.Add("Name", typeof(string));
                dataTable.Columns.Add("Street", typeof(string));
                dataTable.Columns.Add("City", typeof(string));
                dataTable.Columns.Add("Zip", typeof(string));

                foreach (var emp in employees)
                {
                    dataTable.Rows.Add(emp.Name, emp.Address.Street, emp.Address.City, emp.Address.Zip);
                }

                var dataSet = new DataSet();
                dataSet.Tables.Add(dataTable);

                // ------------------------------------------------------------
                // 3. Create a workbook that will act as the Smart Marker template
                // ------------------------------------------------------------
                var workbook = new Workbook();
                var sheet    = workbook.Worksheets[0];
                var cells    = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Street");
                cells["C1"].PutValue("City");
                cells["D1"].PutValue("Zip");

                // Smart marker row – using column names from the DataTable
                cells["A2"].PutValue("&=Employees.Name");
                cells["B2"].PutValue("&=Employees.Street");
                cells["C2"].PutValue("&=Employees.City");
                cells["D2"].PutValue("&=Employees.Zip");

                // ------------------------------------------------------------
                // 4. Process the Smart Markers using the data source
                // ------------------------------------------------------------
                var designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };
                designer.SetDataSource(dataSet);
                designer.Process();

                // ------------------------------------------------------------
                // 5. Save the result to a file
                // ------------------------------------------------------------
                string outputPath = "EmployeesReport.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Smart marker processing completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
