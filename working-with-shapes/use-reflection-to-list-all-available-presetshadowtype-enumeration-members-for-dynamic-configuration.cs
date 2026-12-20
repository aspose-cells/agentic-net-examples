// Title: List all PresetShadowType enumeration members with .NET reflection and apply a chosen shadow preset to a shape in Aspose.Cells for .NET (C#)
// Common Searches: C# how to enumerate PresetShadowType values using reflection in Aspose.Cells | apply a shadow preset to a rectangle shape programmatically with Aspose.Cells | retrieve drawing enum members at runtime for Excel automation in .NET | dynamic selection of PresetShadowType for shape shadow effect in Aspose.Cells | sample code for using reflection to get Aspose.Cells preset shadow types
// Tags: reflection enumerate PresetShadowType Aspose.Cells | apply preset shadow to shape Aspose.Cells | dynamic enum value selection C# Aspose.Cells | runtime retrieval of drawing enum members .NET | set shape shadow effect Excel workbook Aspose.Cells

using System;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example demonstrates using .NET reflection to list every public static member of the PresetShadowType enumeration, prints their names and integer values, then creates a workbook, adds a rectangle shape, selects the first enum value (typically NoShadow), assigns it to the shape's ShadowEffect.PresetType, and saves the file as PresetShadowDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. List all members of the PresetShadowType enumeration using reflection
            // ------------------------------------------------------------
            Type enumType = typeof(PresetShadowType);
            Console.WriteLine("Available PresetShadowType members:");
            FieldInfo[] fields = enumType.GetFields(BindingFlags.Public | BindingFlags.Static);
            foreach (FieldInfo field in fields)
            {
                object rawValue = field.GetValue(null);
                int intValue = Convert.ToInt32(rawValue);
                Console.WriteLine($"{field.Name} = {intValue}");
            }

            // ------------------------------------------------------------
            // 2. Demonstrate dynamic usage of a retrieved enum value
            // ------------------------------------------------------------
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet
            Shape shape = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 100, 100);

            // Choose the first enum value (typically NoShadow) and apply it
            Array enumValues = Enum.GetValues(enumType);
            PresetShadowType selectedShadow = (PresetShadowType)enumValues.GetValue(0);
            shape.ShadowEffect.PresetType = selectedShadow;

            Console.WriteLine($"Applied shadow preset: {shape.ShadowEffect.PresetType}");

            // Save the workbook to verify that the operation succeeded
            string outputPath = "PresetShadowDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
