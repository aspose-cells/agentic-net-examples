using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsStyleDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the output file name
                string outputPath = "StyledOutput.xlsx";

                // Create a new workbook (or load an existing one if a path is provided)
                Workbook workbook;
                if (args.Length > 0 && System.IO.File.Exists(args[0]))
                {
                    workbook = new Workbook(args[0]);
                    Console.WriteLine($"Loaded workbook from \"{args[0]}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put some sample text into cell A1
                Cell targetCell = cells["A1"];
                targetCell.PutValue("Styled Text");

                // Create a new style
                Style style = workbook.CreateStyle();

                // Set bold font
                style.Font.IsBold = true;

                // Set red text color
                style.Font.Color = Color.Red;

                // Apply thin borders on all sides
                style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                // Optionally set border color (black for visibility)
                style.Borders[BorderType.TopBorder].Color = Color.Black;
                style.Borders[BorderType.BottomBorder].Color = Color.Black;
                style.Borders[BorderType.LeftBorder].Color = Color.Black;
                style.Borders[BorderType.RightBorder].Color = Color.Black;

                // Apply the style to the target cell
                targetCell.SetStyle(style);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the style:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}