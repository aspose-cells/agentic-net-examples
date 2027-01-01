// Title: How to set WorkbookDesigner.LineByLine to false for grouping nested objects with Aspose.Cells in C#
// Common Searches: Aspose.Cells WorkbookDesigner LineByLine false example for nested collections | C# smart markers grouping nested objects using WorkbookDesigner | Using named range _CellsSmartMarkers with LineByLine false in Aspose.Cells | Export department and employee data to XLSX with Aspose.Cells smart markers | Process a list of objects as a single block in Aspose.Cells C#
// Tags: WorkbookDesigner LineByLine false grouping | Aspose.Cells smart markers nested collection | C# export department employee to XLSX | named range _CellsSmartMarkers Aspose.Cells | process nested objects as grouped records

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookDesignerLineByLineDemo
{
    // Simple data models
    // The example demonstrates creating an Excel workbook with smart markers for a Department object that contains a list of Employees, defining a named range for the markers, setting WorkbookDesigner.LineByLine to false so the nested Employees collection is treated as a grouped record, binding the data source, processing the markers, and saving the result as an XLSX file.
    public class Employee
    {
        public string Name { get; set; }
        public int Age { get; set; }
    }

    public class Department
    {
        public string Name { get; set; }
        public List<Employee> Employees { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and add smart markers for nested objects
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Department");
            cells["B1"].PutValue("Employee Name");
            cells["C1"].PutValue("Employee Age");

            // Smart markers (LineByLine = false requires a named range)
            cells["A2"].PutValue("&Department.Name");                 // Department name (repeated for each employee)
            cells["B2"].PutValue("&Department.Employees.Name");      // Employee name (nested collection)
            cells["C2"].PutValue("&Department.Employees.Age");       // Employee age (nested collection)

            // Define the range that contains the smart markers and give it the required name.
            // The range must start at A2 and cover enough rows for the data; Aspose will expand it.
            Aspose.Cells.Range smartMarkerRange = cells.CreateRange("A2:C2");
            smartMarkerRange.Name = "_CellsSmartMarkers";

            // ------------------------------------------------------------
            // 2. Prepare nested data source
            // ------------------------------------------------------------
            var departments = new List<Department>
            {
                new Department
                {
                    Name = "Sales",
                    Employees = new List<Employee>
                    {
                        new Employee { Name = "John Doe", Age = 30 },
                        new Employee { Name = "Jane Smith", Age = 28 }
                    }
                },
                new Department
                {
                    Name = "IT",
                    Employees = new List<Employee>
                    {
                        new Employee { Name = "Alice Brown", Age = 35 },
                        new Employee { Name = "Bob White", Age = 40 },
                        new Employee { Name = "Charlie Black", Age = 25 }
                    }
                }
            };

            // ------------------------------------------------------------
            // 3. Configure WorkbookDesigner
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner
            {
                Workbook = workbook,
                // Setting LineByLine to false tells the engine to treat the nested collection as a grouped record.
                LineByLine = false
            };

            // Bind the data source. The name "Department" must match the smart marker prefix.
            designer.SetDataSource("Department", departments);

            // ------------------------------------------------------------
            // 4. Process the smart markers and generate the final workbook
            // ------------------------------------------------------------
            try
            {
                designer.Process(); // processes the whole workbook; the named range limits processing to our markers
                string outputPath = "NestedObjects_Output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
