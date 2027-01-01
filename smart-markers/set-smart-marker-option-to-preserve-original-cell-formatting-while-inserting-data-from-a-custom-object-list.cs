using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace SmartMarkerPreserveFormattingDemo
{
    // Custom data class
    public class Person
    {
        public string Name { get; set; } = string.Empty;
        public int Age { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and set up a template with smart markers
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");

                // Smart marker rows (will be expanded for each Person object)
                sheet.Cells["A2"].PutValue("&=Employees.Name");
                sheet.Cells["B2"].PutValue("&=Employees.Age");

                // Apply distinct formatting to the template cells to verify preservation
                Style templateStyle = workbook.CreateStyle();
                templateStyle.Font.Color = Color.Blue;
                templateStyle.Font.IsBold = true;
                templateStyle.ForegroundColor = Color.LightYellow;
                templateStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the smart marker cells
                sheet.Cells["A2"].SetStyle(templateStyle);
                sheet.Cells["B2"].SetStyle(templateStyle);

                // -----------------------------------------------------------------
                // 2. Prepare the custom object list that will be bound to the smart markers
                // -----------------------------------------------------------------
                List<Person> employees = new List<Person>
                {
                    new Person { Name = "John Doe", Age = 30 },
                    new Person { Name = "Alice Smith", Age = 25 },
                    new Person { Name = "Bob Johnson", Age = 45 }
                };

                // -----------------------------------------------------------------
                // 3. Configure WorkbookDesigner, set the data source, and process smart markers
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource("Employees", employees);

                // Preserve the original cell formatting defined in the template.
                // In recent Aspose.Cells versions this is enabled by default.
                // If using a version that supports SmartMarkerOptions, uncomment the following lines:
                // var options = new SmartMarkerOptions { PreserveCellFormatting = true };
                // designer.SmartMarkerOptions = options;

                // Process the smart markers – this expands the rows and fills data
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the resulting workbook
                // -----------------------------------------------------------------
                string outputPath = "SmartMarkerPreserveFormatting.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}