// Title: Create a vertical two‑color gradient fill for a specific Excel cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to apply a vertical two‑color gradient to a single cell | set gradient background for an Excel cell with Aspose.Cells .NET API | Aspose.Cells SetTwoColorGradient example for cell B2 in C# | apply orange to blue gradient fill to a cell using Aspose.Cells library | retrieve two‑color gradient settings from a styled cell in Aspose.Cells C#
// Tags: Aspose.Cells two‑color gradient fill | vertical gradient style SetTwoColorGradient | C# apply gradient to Excel cell | Excel cell background gradient Aspose.Cells | retrieve gradient settings Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GradientCellDemo
{
    // The sample creates a new workbook, defines an orange‑to‑blue vertical two‑color gradient with SetTwoColorGradient, marks the style as a gradient, applies it to cell B2, prints the gradient configuration, and saves the file as GradientCell.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Create a new style object from the workbook
                Style gradientStyle = workbook.CreateStyle();

                // Define the two colors for the gradient
                Color startColor = Color.FromArgb(255, 255, 200, 0); // Orange
                Color endColor   = Color.FromArgb(255, 0, 120, 215); // Blue

                // Set the two‑color gradient.
                // GradientStyleType.Vertical creates a top‑to‑bottom gradient.
                // Variant = 1 corresponds to the first variant in the Fill Effects dialog.
                gradientStyle.SetTwoColorGradient(startColor, endColor, GradientStyleType.Vertical, 1);

                // Mark the style as a gradient fill (optional, but makes intent explicit)
                gradientStyle.IsGradient = true;

                // Apply the style to a specific cell (e.g., B2)
                Cell targetCell = worksheet.Cells["B2"];
                targetCell.PutValue("Gradient Fill");
                targetCell.SetStyle(gradientStyle);

                // OPTIONAL: Retrieve and display the gradient settings to verify
                TwoColorGradient settings = gradientStyle.GetTwoColorGradientSetting();
                Console.WriteLine("Gradient applied:");
                Console.WriteLine($"  Color 1 : {settings.Color1}");
                Console.WriteLine($"  Color 2 : {settings.Color2}");
                Console.WriteLine($"  Style   : {settings.GradientStyleType}");
                Console.WriteLine($"  Variant : {settings.Variant}");

                // Save the workbook to disk
                string outputPath = "GradientCell.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred while creating the gradient cell:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
