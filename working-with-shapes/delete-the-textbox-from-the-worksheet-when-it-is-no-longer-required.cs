using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Paths to the input and output Excel files.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Get the worksheet that contains the textbox.
        // Here we use the first worksheet; change the index or name as needed.
        Worksheet sheet = workbook.Worksheets[0];

        // The name of the textbox we want to delete.
        const string textboxNameToDelete = "MyTextBox";

        // Access the collection of textboxes on the worksheet.
        TextBoxCollection textBoxes = sheet.TextBoxes;

        // Locate the textbox by its Name property.
        int indexToRemove = -1;
        for (int i = 0; i < textBoxes.Count; i++)
        {
            TextBox tb = textBoxes[i];
            if (tb.Name.Equals(textboxNameToDelete, StringComparison.OrdinalIgnoreCase))
            {
                indexToRemove = i;
                break;
            }
        }

        // Remove the textbox if it was found.
        if (indexToRemove >= 0)
        {
            textBoxes.RemoveAt(indexToRemove);
            Console.WriteLine($"Textbox \"{textboxNameToDelete}\" has been removed.");
        }
        else
        {
            Console.WriteLine($"Textbox \"{textboxNameToDelete}\" was not found on the worksheet.");
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}