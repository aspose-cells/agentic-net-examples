// Title: Bind anonymous C# objects to WorkbookDesigner and use IF conditional smart markers with row repetition in Aspose.Cells for .NET
// Common Searches: how to bind an array of anonymous objects to WorkbookDesigner in Aspose.Cells C# | asp.net generate Excel rows using smart markers repeat operator &= with a collection | syntax for IF conditional smart marker to show Active or Inactive in Aspose.Cells | setting data source for smart markers using SetDataSource method in Aspose.Cells .NET | example of creating an employee list Excel file with smart markers in C#
// Tags: WorkbookDesigner SetDataSource with anonymous collection | smart marker row repeat &= operator | IF conditional smart marker expression | generate Excel workbook using Aspose.Cells smart markers | C# anonymous objects as smart marker data source

using System;
using Aspose.Cells;

namespace SmartMarkersDemo
{
    // The example creates a workbook template with smart markers, uses the '&=' prefix to repeat rows for each employee, applies an IF conditional smart marker to display "Active" or "Inactive", binds an array of anonymous C# objects as the "Employees" data source via WorkbookDesigner.SetDataSource, processes the markers, and saves the populated Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Build a simple template with smart markers
            // Header row
            cells["A1"].PutValue("Name");
            cells["B1"].PutValue("Age");
            cells["C1"].PutValue("Status");

            // Data rows using smart markers
            // The '&=' prefix tells Aspose.Cells to repeat the row for each item in the collection
            cells["A2"].PutValue("&=Employees.Name");
            cells["B2"].PutValue("&=Employees.Age");
            // Conditional smart marker: if IsActive is true show "Active", otherwise "Inactive"
            cells["C2"].PutValue("&IF(Employees.IsActive, \"Active\", \"Inactive\")");

            // Create a collection of anonymous objects to serve as the data source
            var employees = new[]
            {
                new { Name = "Alice",   Age = 28, IsActive = true  },
                new { Name = "Bob",     Age = 35, IsActive = false },
                new { Name = "Charlie", Age = 22, IsActive = true  }
            };

            // Set the data source for the smart markers
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource("Employees", employees);

            // Process the smart markers – this will expand the template rows and apply the conditional logic
            try
            {
                designer.Process();
                // Save the result
                string outputPath = "SmartMarkersOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Smart markers processed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing smart markers:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
