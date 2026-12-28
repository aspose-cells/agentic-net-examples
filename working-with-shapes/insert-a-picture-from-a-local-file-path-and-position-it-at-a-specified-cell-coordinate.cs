using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        //   0 - full path to the image file to insert
        //   1 - cell address where the picture's upper‑left corner will be placed (e.g., "B2")
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <imagePath> <cellAddress>");
            return;
        }

        string imagePath = args[0];
        string cellAddress = args[1];

        // Validate image file existence
        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
            return;
        }

        // Convert the cell address (e.g., "B2") to zero‑based row and column indices
        if (!TryParseCellAddress(cellAddress, out int row, out int column))
        {
            Console.WriteLine($"Error: Invalid cell address '{cellAddress}'.");
            return;
        }

        try
        {
            // Create a new workbook and obtain the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Insert the picture anchored at the specified cell
            int pictureIndex = sheet.Pictures.Add(row, column, imagePath);
            Picture picture = sheet.Pictures[pictureIndex];

            // Optional: set the picture to free‑floating so it does not move with cells
            picture.Placement = PlacementType.FreeFloating;

            // Save the workbook
            string outputPath = "output_with_picture.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Picture inserted successfully. Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
        }
    }

    // Parses a cell address like "C5" into zero‑based row and column indices.
    // Returns true if parsing succeeds; otherwise false.
    static bool TryParseCellAddress(string address, out int row, out int column)
    {
        row = -1;
        column = -1;

        if (string.IsNullOrWhiteSpace(address))
            return false;

        int i = 0;
        // Extract column letters
        while (i < address.Length && char.IsLetter(address[i]))
            i++;

        if (i == 0 || i == address.Length)
            return false;

        string colPart = address.Substring(0, i).ToUpperInvariant();
        string rowPart = address.Substring(i);

        // Convert column letters to a zero‑based index (A=0, B=1, ..., Z=25, AA=26, etc.)
        column = 0;
        foreach (char c in colPart)
        {
            if (c < 'A' || c > 'Z')
                return false;
            column = column * 26 + (c - 'A' + 1);
        }
        column--; // zero‑based

        // Convert row number to zero‑based index
        if (!int.TryParse(rowPart, out int rowNumber) || rowNumber < 1)
            return false;

        row = rowNumber - 1;
        return true;
    }
}