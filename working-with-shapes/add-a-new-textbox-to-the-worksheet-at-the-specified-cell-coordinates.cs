using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Default cell address and size for the textbox.
        // You can override them by passing arguments:
        //   arg0 - cell address (e.g., "C5")
        //   arg1 - width in pixels (e.g., "250")
        //   arg2 - height in pixels (e.g., "120")
        string cellAddress = "C5";
        int width = 200;
        int height = 100;

        if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            cellAddress = args[0];

        if (args.Length >= 3)
        {
            int.TryParse(args[1], out width);
            int.TryParse(args[2], out height);
        }

        try
        {
            // Create a new workbook (in-memory).
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Resolve the cell address to zero‑based row and column indices.
            Cells cells = worksheet.Cells;

            // Access the cell; this will create it if it does not exist.
            Cell targetCell = cells[cellAddress];
            int row = targetCell.Row;
            int column = targetCell.Column;

            // Add a new textbox anchored at the specified cell.
            // Parameters: upper‑left row, upper‑left column, width (pixels), height (pixels)
            int textboxIndex = worksheet.TextBoxes.Add(row, column, width, height);
            TextBox textBox = worksheet.TextBoxes[textboxIndex];

            // Configure the textbox appearance.
            textBox.Text = $"Textbox placed at {cellAddress}";
            textBox.Font.Color = Color.Blue;
            textBox.Font.Size = 12;
            textBox.Font.IsBold = true;
            textBox.Fill.SolidFill.Color = Color.LightYellow;
            textBox.Line.Weight = 1.5;
            textBox.Line.DashStyle = MsoLineDashStyle.Solid;
            textBox.Placement = PlacementType.FreeFloating; // does not move/resize with cells

            // Save the workbook to a file.
            const string outputFile = "AddTextBoxDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as '{outputFile}'. TextBox added at cell {cellAddress}.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}