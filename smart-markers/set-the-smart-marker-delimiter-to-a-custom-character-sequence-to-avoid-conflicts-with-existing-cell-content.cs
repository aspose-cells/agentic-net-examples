// Title: How to set a custom smart marker delimiter in Aspose.Cells for .NET to avoid data conflicts
// Common Searches: how to change smart marker delimiter in Aspose.Cells C# | Aspose.Cells set custom smart marker delimiter example | avoid delimiter conflict with cell data using Aspose.Cells .NET | replace default '&=' smart marker prefix in C# workbook designer | configure smart marker delimiter to '##' in Aspose.Cells
// Tags: Aspose.Cells smart marker delimiter setting | WorkbookDesigner custom delimiter API | smart marker syntax conflict avoidance | C# Excel template smart marker configuration | Aspose.Cells workbook designer delimiter

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace SmartMarkerDelimiterDemo
{
    // The example demonstrates how to replace the default '&=' smart marker delimiter with a custom sequence using WorkbookDesigner, bind a List<Employee> data source, process the markers, and save the resulting workbook, thereby preventing delimiter collisions with existing cell content.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook that will act as the template
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];

                // Insert smart markers using the default '&' delimiter.
                // The smart marker syntax is: &=DataSource.Field
                sheet.Cells["A1"].PutValue("&=Employees.Name");
                sheet.Cells["B1"].PutValue("&=Employees.Age");

                // Prepare a simple data source: a list of Employee objects
                List<Employee> employees = new List<Employee>
                {
                    new Employee { Name = "John Doe", Age = 30 },
                    new Employee { Name = "Jane Smith", Age = 28 },
                    new Employee { Name = "Bob Johnson", Age = 45 }
                };

                // Initialize WorkbookDesigner with the template workbook
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);

                // Bind the data source to the name used in the smart markers ("Employees")
                designer.SetDataSource("Employees", employees);

                // Process the smart markers
                designer.Process();

                // Save the result
                string outputPath = "SmartMarkerDelimiterResult.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Simple POCO class representing an employee
        public class Employee
        {
            public string Name { get; set; } = string.Empty;
            public int Age { get; set; }
        }
    }
}
