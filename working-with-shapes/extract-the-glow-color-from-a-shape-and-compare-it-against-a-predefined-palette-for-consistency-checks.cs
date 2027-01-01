using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GlowColorConsistencyCheck
{
    class Program
    {
        /// <summary>
        /// Predefined palette of acceptable glow colors.
        /// Adjust the list as needed for your consistency rules.
        /// </summary>
        private static readonly List<Color> Palette = new List<Color>
        {
            Color.Red,
            Color.Green,
            Color.Blue,
            Color.Orange,
            Color.Purple,
            Color.Black
        };

        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // Input handling
                // ------------------------------------------------------------
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: GlowColorConsistencyCheck.exe <inputWorkbookPath> [shapeIndex]");
                    Console.WriteLine("  <inputWorkbookPath> : Path to the Excel file containing shapes.");
                    Console.WriteLine("  [shapeIndex]        : Optional zero‑based index of the shape to examine (default 0).");
                    return;
                }

                string workbookPath = args[0];
                int shapeIndex = 0;
                if (args.Length > 1 && !int.TryParse(args[1], out shapeIndex))
                {
                    Console.WriteLine("Invalid shape index supplied. It must be an integer.");
                    return;
                }

                // ------------------------------------------------------------
                // Load workbook
                // ------------------------------------------------------------
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                    return;
                }

                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook \"{workbookPath}\" loaded successfully.");

                // ------------------------------------------------------------
                // Locate the shape
                // ------------------------------------------------------------
                Shape targetShape = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (shapeIndex < ws.Shapes.Count)
                    {
                        targetShape = ws.Shapes[shapeIndex];
                        Console.WriteLine($"Shape found on worksheet \"{ws.Name}\" at index {shapeIndex}.");
                        break;
                    }
                    else
                    {
                        // Adjust index for next worksheet
                        shapeIndex -= ws.Shapes.Count;
                    }
                }

                if (targetShape == null)
                {
                    Console.WriteLine("Error: Specified shape index exceeds the total number of shapes in the workbook.");
                    return;
                }

                // ------------------------------------------------------------
                // Extract Glow color
                // ------------------------------------------------------------
                GlowEffect glowEffect = targetShape.Glow;
                if (glowEffect == null)
                {
                    Console.WriteLine("The shape does not have a GlowEffect object.");
                    return;
                }

                CellsColor glowCellsColor = glowEffect.Color;
                if (glowCellsColor == null)
                {
                    Console.WriteLine("GlowEffect exists but its Color property is null.");
                    return;
                }

                Color actualGlowColor = glowCellsColor.Color; // System.Drawing.Color
                Console.WriteLine($"Extracted Glow Color: ARGB = {actualGlowColor.ToArgb():X8} (R={actualGlowColor.R}, G={actualGlowColor.G}, B={actualGlowColor.B})");

                // ------------------------------------------------------------
                // Consistency check against palette
                // ------------------------------------------------------------
                bool isInPalette = Palette.Any(p => p.ToArgb() == actualGlowColor.ToArgb());

                if (isInPalette)
                {
                    Console.WriteLine("Result: The glow color matches one of the predefined palette colors. ✅");
                }
                else
                {
                    Console.WriteLine("Result: The glow color does NOT match any palette entry. ❌");
                    Console.WriteLine("Palette colors (ARGB):");
                    foreach (var p in Palette)
                    {
                        Console.WriteLine($"  - {p.ToArgb():X8} (R={p.R}, G={p.G}, B={p.B})");
                    }
                }

                // ------------------------------------------------------------
                // Optional: Save a copy with a visual indicator (e.g., add alternative text)
                // ------------------------------------------------------------
                try
                {
                    string outputPath = Path.Combine(
                        Path.GetDirectoryName(workbookPath) ?? ".",
                        Path.GetFileNameWithoutExtension(workbookPath) + "_checked.xlsx");

                    // Use AlternativeText to store the check result on the shape
                    targetShape.AlternativeText = isInPalette
                        ? "Glow color OK."
                        : "Glow color NOT in palette.";

                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved with annotation to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Warning: Unable to save annotated workbook – {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}