// Title: Create a C# dictionary that maps Aspose.Cells PresetShadowType enum values to user‑friendly descriptions for UI display
// Common Searches: how to convert Aspose.Cells PresetShadowType enum to readable strings in C# | C# example for mapping shape shadow preset types to description labels using Aspose.Cells | display list of PresetShadowType options with friendly names in a .NET Excel application | prompt user to select a shadow preset and apply it to a shape in Aspose.Cells | generate UI dropdown items for shape shadow effects in Aspose.Cells C#
// Tags: Aspose.Cells preset shadow enum mapping | C# dictionary for enum descriptions | Excel shape shadow effect selection | friendly shadow type labels for UI | apply selected preset shadow to shape | generate dropdown items for shape shadows

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace PresetShadowMappingDemo
{
    // The sample builds a Dictionary<PresetShadowType,string> that pairs each Aspose.Cells PresetShadowType with a clear, user‑friendly description, shows the mapping, lets the user pick a shadow type, applies the chosen preset to a rectangle shape in a workbook, and saves the Excel file.
    class Program
    {
        static Dictionary<PresetShadowType, string> GetPresetShadowDescriptions()
        {
            return new Dictionary<PresetShadowType, string>
            {
                { PresetShadowType.NoShadow, "No shadow." },
                { PresetShadowType.Custom, "Custom shadow." },
                { PresetShadowType.OffsetDiagonalBottomRight, "Outer shadow offset diagonal bottom right." },
                { PresetShadowType.OffsetBottom, "Outer shadow offset bottom." },
                { PresetShadowType.OffsetDiagonalBottomLeft, "Outer shadow offset diagonal bottom left." },
                { PresetShadowType.OffsetRight, "Outer shadow offset right." },
                { PresetShadowType.OffsetCenter, "Outer shadow offset center." },
                { PresetShadowType.OffsetLeft, "Outer shadow offset left." },
                { PresetShadowType.OffsetDiagonalTopRight, "Outer shadow offset diagonal top right." },
                { PresetShadowType.OffsetTop, "Outer shadow offset top." },
                { PresetShadowType.OffsetDiagonalTopLeft, "Outer shadow offset diagonal top left." },
                { PresetShadowType.InsideDiagonalTopLeft, "Inner shadow inside diagonal top left." },
                { PresetShadowType.InsideTop, "Inner shadow inside top." },
                { PresetShadowType.InsideDiagonalTopRight, "Inner shadow inside diagonal top right." },
                { PresetShadowType.InsideLeft, "Inner shadow inside left." },
                { PresetShadowType.InsideCenter, "Inner shadow inside center." },
                { PresetShadowType.InsideRight, "Inner shadow inside right." },
                { PresetShadowType.InsideDiagonalBottomLeft, "Inner shadow inside diagonal bottom left." },
                { PresetShadowType.InsideBottom, "Inner shadow inside bottom." },
                { PresetShadowType.InsideDiagonalBottomRight, "Inner shadow inside diagonal bottom right." },
                { PresetShadowType.PerspectiveDiagonalUpperLeft, "Outer shadow perspective diagonal upper left." },
                { PresetShadowType.PerspectiveDiagonalUpperRight, "Outer shadow perspective diagonal upper right." },
                { PresetShadowType.Below, "Outer shadow below." },
                { PresetShadowType.PerspectiveDiagonalLowerLeft, "Outer shadow perspective diagonal lower left." },
                { PresetShadowType.PerspectiveDiagonalLowerRight, "Outer shadow perspective diagonal lower right." }
            };
        }

        /// <summary>
        /// Displays the mapping in the console.
        /// </summary>
        static void ShowMapping(Dictionary<PresetShadowType, string> map)
        {
            Console.WriteLine("PresetShadowType → Description");
            Console.WriteLine(new string('-', 50));
            foreach (var kvp in map)
            {
                Console.WriteLine($"{kvp.Key,30} → {kvp.Value}");
            }
            Console.WriteLine();
        }

        /// <summary>
        /// Prompts the user to select a shadow type by entering its numeric value.
        /// Returns the selected PresetShadowType or null if the input is invalid.
        /// </summary>
        static PresetShadowType? PromptUserSelection()
        {
            Console.WriteLine("Enter the numeric value of the desired shadow type (e.g., 2 for OffsetDiagonalBottomRight):");
            string input = Console.ReadLine();
            if (int.TryParse(input, out int numeric))
            {
                if (Enum.IsDefined(typeof(PresetShadowType), numeric))
                {
                    return (PresetShadowType)numeric;
                }
            }
            Console.WriteLine("Invalid selection.");
            return null;
        }

        static void Main(string[] args)
        {
            try
            {
                // 1. Build the mapping dictionary.
                var shadowMap = GetPresetShadowDescriptions();

                // 2. Show the mapping to the user.
                ShowMapping(shadowMap);

                // 3. Ask the user to pick a shadow type.
                PresetShadowType? chosenShadow = PromptUserSelection();
                if (chosenShadow == null)
                {
                    Console.WriteLine("Exiting because no valid shadow type was chosen.");
                    return;
                }

                // 4. Create a workbook and add a shape to demonstrate the chosen shadow.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape.
                Shape shape = sheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
                shape.Name = "DemoShape";

                // Apply the selected preset shadow.
                shape.ShadowEffect.PresetType = chosenShadow.Value;
                Console.WriteLine($"Applied shadow type: {chosenShadow.Value} ({shadowMap[chosenShadow.Value]})");

                // Optional: set a visible fill so the shape is easy to see.
                shape.Fill.FillType = FillType.Solid;
                shape.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;
                shape.Line.Weight = 1.5;
                shape.Line.DashStyle = MsoLineDashStyle.Solid;

                // Save the workbook.
                string outputPath = "PresetShadowMappingDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Open it to see the shape with the selected shadow.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
