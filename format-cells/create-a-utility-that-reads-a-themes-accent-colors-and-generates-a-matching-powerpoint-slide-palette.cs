using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace ThemePaletteGenerator
{
    class Program
    {
        /// <summary>
        /// Reads the accent colors from an Excel workbook theme and creates a PowerPoint presentation
        /// whose first slide master uses the same accent colors.
        /// </summary>
        /// <param name="args">
        /// args[0] – path to the source Excel file (optional, default = "input.xlsx").
        /// args[1] – path to the destination PowerPoint file (optional, default = "output.pptx").
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input and output file names
            string excelPath = args.Length > 0 ? args[0] : "input.xlsx";
            string pptxPath = args.Length > 1 ? args[1] : "output.pptx";

            // Validate the Excel file exists
            if (!File.Exists(excelPath))
            {
                Console.Error.WriteLine($"Error: Excel file \"{excelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(excelPath))
                {
                    // Retrieve the first five accent colors from the workbook theme
                    Color[] accentColors = new Color[5];
                    accentColors[0] = workbook.GetThemeColor(ThemeColorType.Accent1);
                    accentColors[1] = workbook.GetThemeColor(ThemeColorType.Accent2);
                    accentColors[2] = workbook.GetThemeColor(ThemeColorType.Accent3);
                    accentColors[3] = workbook.GetThemeColor(ThemeColorType.Accent4);
                    accentColors[4] = workbook.GetThemeColor(ThemeColorType.Accent5);

                    // Ensure we actually obtained colors
                    if (accentColors[0] == Color.Empty)
                    {
                        Console.Error.WriteLine("Error: Unable to retrieve accent colors from the workbook theme.");
                        return;
                    }

                    // Attempt to create a PowerPoint presentation using Aspose.Slides (loaded at runtime)
                    CreatePresentationIfAvailable(pptxPath, accentColors);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a PowerPoint file using Aspose.Slides if the assembly is available.
        /// The method uses reflection/dynamic to avoid a compile‑time dependency.
        /// </summary>
        private static void CreatePresentationIfAvailable(string pptxPath, Color[] accentColors)
        {
            try
            {
                // Load Aspose.Slides assembly dynamically
                Assembly slidesAsm = Assembly.Load("Aspose.Slides");
                if (slidesAsm == null)
                {
                    Console.WriteLine("Aspose.Slides assembly not found. Skipping PPTX generation.");
                    return;
                }

                // Get required types
                Type presentationType = slidesAsm.GetType("Aspose.Slides.Presentation");
                Type shapeType = slidesAsm.GetType("Aspose.Slides.ShapeType");
                Type fillType = slidesAsm.GetType("Aspose.Slides.FillType");
                Type saveFormatType = slidesAsm.GetType("Aspose.Slides.Export.SaveFormat");

                if (presentationType == null || shapeType == null || fillType == null || saveFormatType == null)
                {
                    Console.WriteLine("Required Aspose.Slides types not found. Skipping PPTX generation.");
                    return;
                }

                // Create a new presentation instance
                dynamic presentation = Activator.CreateInstance(presentationType);
                if (presentation == null)
                {
                    Console.WriteLine("Failed to create Presentation instance. Skipping PPTX generation.");
                    return;
                }

                // Access the first slide master and its color scheme
                dynamic master = presentation.SlideMasters[0];
                dynamic colorScheme = master.ColorScheme;

                // Map Excel accent colors to PowerPoint accent slots
                colorScheme.Accent1 = accentColors[0];
                colorScheme.Accent2 = accentColors[1];
                colorScheme.Accent3 = accentColors[2];
                colorScheme.Accent4 = accentColors[3];
                colorScheme.Accent5 = accentColors[4];

                // Add a sample slide to demonstrate the palette
                dynamic slide = presentation.Slides.AddEmptySlide(master);
                dynamic rect = slide.Shapes.AddAutoShape(
                    Enum.Parse(shapeType, "Rectangle"), 50, 50, 400, 200);

                // Set fill and line colors using the accent colors
                rect.FillFormat.FillType = Enum.Parse(fillType, "Solid");
                rect.FillFormat.SolidFillColor.Color = colorScheme.Accent1;
                rect.LineFormat.FillFormat.FillType = Enum.Parse(fillType, "Solid");
                rect.LineFormat.FillFormat.SolidFillColor.Color = colorScheme.Accent2;
                rect.AddTextFrame("Accent1 background, Accent2 border");

                // Save the presentation
                object pptxFormat = Enum.Parse(saveFormatType, "Pptx");
                presentation.Save(pptxPath, pptxFormat);
                Console.WriteLine($"Presentation saved successfully to \"{pptxPath}\".");
            }
            catch (FileNotFoundException)
            {
                Console.WriteLine("Aspose.Slides assembly not found. Skipping PPTX generation.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error while creating PowerPoint: {ex.Message}");
            }
        }
    }
}