// Title: How to assign a unique name to a TextBox shape in Aspose.Cells for C# and retrieve it later
// Common Searches: C# Aspose.Cells set Name property on TextBox shape for later access | retrieve a specific textbox from an Excel workbook using its name with Aspose.Cells | Aspose.Cells example for naming and updating a TextBox shape after workbook reload | identify and modify a textbox shape by name in an Excel file using Aspose.Cells | Aspose.Cells shape collection index by name C# tutorial
// Tags: Aspose.Cells textbox shape naming | retrieve shape by name Aspose.Cells C# | modify textbox properties after workbook load | Excel shape identification with Aspose.Cells | C# Aspose.Cells shape manipulation example

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextboxNamingDemo
{
    // Demonstrates creating a workbook, adding a TextBox shape, assigning a unique Name for later identification, saving the file, reloading it, retrieving the shape by its Name, updating its text and line weight, and saving the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Add a TextBox shape to the worksheet
                // Parameters: type, upperLeftRow, upperLeftColumn, top, left, height, width
                Shape textBox = sheet.Shapes.AddShape(
                    MsoDrawingType.TextBox, // Shape type
                    2,                      // Upper left row (zero‑based)
                    1,                      // Upper left column (zero‑based)
                    0,                      // Top offset (in points)
                    0,                      // Left offset (in points)
                    200,                    // Height (in points)
                    300);                   // Width (in points)

                // Assign a unique name to the textbox for later identification
                string uniqueName = "MyUniqueTextbox_001";
                textBox.Name = uniqueName;

                // Set initial text and basic formatting
                textBox.Text = "Initial Text";
                textBox.Line.Weight = 1.5; // Line thickness

                Console.WriteLine($"Textbox created with Name = \"{uniqueName}\"");

                // Save the workbook after creation
                string initialFile = "TextboxDemo_Initial.xlsx";
                workbook.Save(initialFile);
                Console.WriteLine($"Workbook saved as \"{initialFile}\"");

                // -----------------------------------------------------------------
                // Later manipulation: retrieve the textbox by its unique name
                // -----------------------------------------------------------------
                // Ensure the file exists before loading
                if (!File.Exists(initialFile))
                {
                    Console.WriteLine($"Error: File \"{initialFile}\" not found.");
                    return;
                }

                // Reload the workbook to simulate a separate operation
                Workbook loadedWorkbook = new Workbook(initialFile);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                // Retrieve the shape using its name
                Shape retrievedBox = null;
                try
                {
                    retrievedBox = loadedSheet.Shapes[uniqueName];
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error retrieving shape: {ex.Message}");
                }

                if (retrievedBox == null)
                {
                    Console.WriteLine($"Error: Shape with name \"{uniqueName}\" was not found.");
                    return;
                }

                // Modify the textbox properties
                retrievedBox.Text = "Updated Text after Retrieval";
                retrievedBox.Line.Weight = 2.0; // Updated line thickness

                Console.WriteLine($"Textbox \"{uniqueName}\" retrieved and modified.");

                // Save the workbook after manipulation
                string finalFile = "TextboxDemo_Final.xlsx";
                loadedWorkbook.Save(finalFile);
                Console.WriteLine($"Modified workbook saved as \"{finalFile}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
