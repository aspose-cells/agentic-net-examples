// Title: C# reusable method to add a ContentTypeProperty and configure its IsNillable flag in an Aspose.Cells workbook
// Common Searches: how to add a custom ContentTypeProperty to an Excel workbook using Aspose.Cells in C# | Aspose.Cells set IsNillable flag for a content type property .NET | C# helper function for adding nillable content type properties with Aspose.Cells | example of adding text and DateTime ContentTypeProperty with IsNillable in Aspose.Cells | save Excel file after adding ContentTypeProperties using Aspose.Cells C#
// Tags: Aspose.Cells ContentTypeProperty addition | C# configure IsNillable for Excel custom property | Manipulating ContentTypeProperties collection in Aspose.Cells | Custom content type property in Excel workbook .NET | Saving workbook after adding ContentTypeProperties with Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsContentTypeDemo
{
    // Provides a static C# method that validates inputs, adds a new ContentTypeProperty to a Workbook's ContentTypeProperties collection, sets its IsNillable flag based on a boolean argument, and returns the property. The sample demonstrates adding both text and DateTime properties with different IsNillable settings and saves the workbook to persist the custom properties.
    class Program
    {
        /// <param name="workbook">The workbook to which the property will be added.</param>
        /// <param name="name">The name (identifier) of the property.</param>
        /// <param name="value">The value of the property.</param>
        /// <param name="type">The type of the property (e.g., "text", "DateTime").</param>
        /// <param name="isNillable">If true, the property is marked as nillable (can be empty).</param>
        /// <returns>The created ContentTypeProperty instance.</returns>
        static ContentTypeProperty AddContentTypeProperty(Workbook workbook, string name, string value, string type, bool isNillable)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Property name cannot be null or empty.", nameof(name));

            // Add the property to the collection. The Add method returns the index of the new entry.
            int index = workbook.ContentTypeProperties.Add(name, value, type);

            // Retrieve the property either by index or by name.
            ContentTypeProperty prop = workbook.ContentTypeProperties[index];

            // Ensure the retrieved property matches the requested name (defensive check).
            if (!string.Equals(prop.Name, name, StringComparison.Ordinal))
            {
                // Fallback to name lookup if something unexpected happened.
                prop = workbook.ContentTypeProperties[name];
            }

            // Set the IsNillable flag as requested.
            prop.IsNillable = isNillable;

            return prop;
        }

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty Excel file).
                Workbook workbook = new Workbook();

                // Example 1: Add a text property that is nillable.
                ContentTypeProperty prop1 = AddContentTypeProperty(
                    workbook,
                    name: "Author",
                    value: "Aspose",
                    type: "text",
                    isNillable: true);

                Console.WriteLine($"Added property '{prop1.Name}' with IsNillable = {prop1.IsNillable}");

                // Example 2: Add a DateTime property that is NOT nillable.
                string dateTimeValue = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss");
                ContentTypeProperty prop2 = AddContentTypeProperty(
                    workbook,
                    name: "GeneratedOn",
                    value: dateTimeValue,
                    type: "DateTime",
                    isNillable: false);

                Console.WriteLine($"Added property '{prop2.Name}' with IsNillable = {prop2.IsNillable}");

                // Save the workbook to demonstrate that the properties are persisted.
                string outputPath = "ContentTypePropertiesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors to the console.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
