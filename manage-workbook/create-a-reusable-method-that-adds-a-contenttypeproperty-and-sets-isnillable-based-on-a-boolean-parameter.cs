// Title: How to add a reusable ContentTypeProperty with an IsNillable option in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add custom ContentTypeProperty and make it nillable | Create a helper method to set IsNillable on Excel custom properties using Aspose.Cells | C# Aspose.Cells add content type property with boolean IsNillable parameter | Reusable function for adding nillable ContentTypeProperty in Aspose.Cells workbook | How to set IsNillable flag for custom workbook properties in Aspose.Cells .NET
// Tags: Aspose.Cells add ContentTypeProperty C# | ContentTypeProperty IsNillable Aspose.Cells | custom workbook property helper .NET | Excel custom content type property Aspose | reusable method add nillable property Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsContentTypePropertyDemo
{
    // Demonstrates a static C# method that adds a ContentTypeProperty to an Aspose.Cells Workbook, assigns its name, value, and type, and configures the IsNillable flag based on a boolean argument, with examples for text and DateTime properties and saving the workbook as XLSX.
    class Program
    {
        /// <param name="workbook">The workbook to modify.</param>
        /// <param name="name">The name of the property.</param>
        /// <param name="value">The value of the property.</param>
        /// <param name="type">The type of the property (e.g., "text", "DateTime").</param>
        /// <param name="isNillable">If true, the property can be empty (nillable).</param>
        static void AddContentTypeProperty(Workbook workbook, string name, string value, string type, bool isNillable)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Property name cannot be null or empty.", nameof(name));

            // Add the property; the Add method returns the index of the newly added property.
            int index = workbook.ContentTypeProperties.Add(name, value, type);

            // Retrieve the property by index and set the IsNillable flag.
            ContentTypeProperty prop = workbook.ContentTypeProperties[index];
            prop.IsNillable = isNillable;

            // Optional: ensure other fields are consistent (they are already set by Add, but we set them explicitly for clarity).
            prop.Name = name;
            prop.Value = value;
            prop.Type = type;
        }

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty).
                Workbook workbook = new Workbook();

                // Example 1: Add a nillable text property.
                AddContentTypeProperty(workbook, "Author", "Aspose", "text", true);

                // Example 2: Add a non‑nillable DateTime property.
                string dateTimeValue = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss");
                AddContentTypeProperty(workbook, "CreatedOn", dateTimeValue, "DateTime", false);

                // Save the workbook to the current directory.
                string outputPath = Path.Combine(Environment.CurrentDirectory, "ContentTypePropertiesDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("Properties added:");
                foreach (ContentTypeProperty prop in workbook.ContentTypeProperties)
                {
                    Console.WriteLine($"- Name: {prop.Name}, Value: {prop.Value}, Type: {prop.Type}, IsNillable: {prop.IsNillable}");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
