using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate cells with sample data
        cells["A1"].PutValue("Hello");
        cells["B1"].PutValue("World");

        // Set a formula that concatenates A1 and B1 with a space
        cells["C1"].Formula = "=CONCATENATE(A1, \" \", B1)";

        // Calculate the formula so that C1 contains the combined text
        workbook.CalculateFormula();

        // Add a textbox shape to the worksheet
        // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height (pixels), width (pixels)
        Shape textBox = worksheet.Shapes.AddTextBox(2, 0, 2, 0, 30, 200);

        // Link the shape to cell C1 so it reflects the cell's value
        textBox.LinkedCell = "$C$1";

        // Ensure the shape displays the combined text (the linked cell updates the shape automatically,
        // but we set the Text property explicitly to guarantee the display after calculation)
        textBox.Text = cells["C1"].StringValue;

        // Optionally, adjust the text formatting
        textBox.Font.Size = 12;
        textBox.Font.Color = System.Drawing.Color.Blue;

        // Save the workbook
        string outputPath = "LinkedShapeConcatDemo.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved to '{outputPath}'.");
        Console.WriteLine($"Cell C1 value: {cells["C1"].StringValue}");
        Console.WriteLine($"Shape linked to C1 displays: {textBox.Text}");
    }
}