using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextBoxByName
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbooks
            const string createdFile = "CreatedWorkbook.xlsx";
            const string modifiedFile = "ModifiedWorkbook.xlsx";

            // -----------------------------------------------------------------
            // Step 1: Create a new workbook and add a named TextBox
            // -----------------------------------------------------------------
            try
            {
                // Create a new workbook with a single worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "DemoSheet";

                // Add a TextBox (row index, column index, height, width)
                int tbIndex = ws.TextBoxes.Add(2, 2, 200, 300);
                TextBox tb = ws.TextBoxes[tbIndex];

                // Assign a unique name to the TextBox
                tb.Name = "MyUniqueTextBox";

                // Set initial properties
                tb.Text = "Initial Text";
                tb.Font.Size = 12;
                tb.Font.Color = Color.DarkBlue;
                tb.Font.IsBold = true;
                tb.Fill.SolidFill.Color = Color.LightYellow;
                tb.Line.Weight = 2;
                // Line color property is not available in some versions; omitted for compatibility

                // Save the workbook containing the TextBox
                wb.Save(createdFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with TextBox saved to '{createdFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during creation of the workbook:");
                Console.WriteLine(ex.Message);
                return;
            }

            // -----------------------------------------------------------------
            // Step 2: Load the workbook and retrieve the TextBox by its assigned name
            // -----------------------------------------------------------------
            try
            {
                // Ensure the file exists before loading
                if (!File.Exists(createdFile))
                {
                    Console.WriteLine($"File '{createdFile}' not found.");
                    return;
                }

                // Load the previously saved workbook
                Workbook wb = new Workbook(createdFile);
                Worksheet ws = wb.Worksheets[0];

                // Search for the TextBox with the specific Name
                TextBox targetTextBox = null;
                foreach (TextBox tb in ws.TextBoxes)
                {
                    if (tb.Name == "MyUniqueTextBox")
                    {
                        targetTextBox = tb;
                        break;
                    }
                }

                if (targetTextBox == null)
                {
                    Console.WriteLine("TextBox with the name 'MyUniqueTextBox' was not found.");
                    return;
                }

                // Modify properties of the retrieved TextBox
                targetTextBox.Text = "Modified Text after retrieval";
                targetTextBox.Font.Size = 16;
                targetTextBox.Font.Color = Color.Red;
                targetTextBox.Font.IsItalic = true;
                targetTextBox.Fill.SolidFill.Color = Color.LightCoral;
                targetTextBox.Line.Weight = 3;
                // Line color property omitted for compatibility

                // Save the modified workbook
                wb.Save(modifiedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to '{modifiedFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during retrieval/modification of the TextBox:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}