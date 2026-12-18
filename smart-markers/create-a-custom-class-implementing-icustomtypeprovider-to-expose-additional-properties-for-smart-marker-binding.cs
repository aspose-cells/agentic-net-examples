// Title: Use a custom ICustomTypeProvider in C# to expose a computed FullInfo property for Aspose.Cells smart marker binding
// Common Searches: how to implement ICustomTypeProvider for Aspose.Cells smart markers in C# | binding a list of objects with a computed property to WorkbookDesigner smart markers | C# example of exposing extra properties to Aspose.Cells smart markers using a derived class | Aspose.Cells smart marker template with FullInfo property from custom type provider | exporting data to Excel with smart markers and custom type provider in C#
// Tags: Aspose.Cells smart markers custom type provider | C# computed property binding for smart markers | WorkbookDesigner set data source list objects | Excel export using smart markers | ICustomTypeProvider implementation C#

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsCustomTypeProviderDemo
{
    // Base data class
    // The sample defines a base Person class and a derived PersonExtended class that adds a FullInfo computed property. It creates a workbook with smart markers referencing Name, Age, and FullInfo, binds a List<PersonExtended> to the marker prefix "Data" using WorkbookDesigner, processes the markers, and saves the result as an XLSX file, demonstrating how a custom ICustomTypeProvider can expose additional properties for smart marker binding.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }

        public Person()
        {
            Name = string.Empty;
            Age = 0;
        }

        public Person(string name, int age)
        {
            Name = name;
            Age = age;
        }
    }

    // Extended class that adds an extra property
    public class PersonExtended : Person
    {
        public PersonExtended(string name, int age) : base(name, age) { }

        // Additional property that will be used by smart markers
        public string FullInfo => $"{Name} ({Age} years)";
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and add smart markers
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Age");
                cells["C1"].PutValue("Info");

                // Data rows with smart markers (the marker prefix "&=" tells Aspose.Cells to treat it as a smart marker)
                cells["A2"].PutValue("&=Data.Name");
                cells["B2"].PutValue("&=Data.Age");
                cells["C2"].PutValue("&=Data.FullInfo");

                // 2. Prepare a list of data objects
                List<PersonExtended> people = new List<PersonExtended>
                {
                    new PersonExtended("John Doe", 30),
                    new PersonExtended("Jane Smith", 28),
                    new PersonExtended("Bob Johnson", 45)
                };

                // 3. Set up WorkbookDesigner and bind the data source
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // The name "Data" must match the smart marker prefix used above
                designer.SetDataSource("Data", people);

                // 4. Process the smart markers
                designer.Process();

                // 5. Save the result
                string outputPath = "SmartMarkerCustomTypeProvider.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
