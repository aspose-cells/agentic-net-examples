using System;
using System.Reflection;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            var workbook = new Workbook();

            // Access the first worksheet
            var worksheet = workbook.Worksheets[0];

            // Get the worksheet protection object
            var protection = worksheet.Protection;

            // Use reflection to set properties that may not exist in older versions
            Type protType = protection.GetType();

            // Allow users to change column widths (formatting columns)
            PropertyInfo fmtColsProp = protType.GetProperty("AllowFormattingColumns");
            if (fmtColsProp != null && fmtColsProp.CanWrite)
            {
                fmtColsProp.SetValue(protection, true);
            }

            // Disable drag‑and‑drop column reordering if the property is available
            PropertyInfo dragDropProp = protType.GetProperty("AllowDragAndDropColumnReordering");
            if (dragDropProp != null && dragDropProp.CanWrite)
            {
                dragDropProp.SetValue(protection, false);
            }

            // Set a password for the protection (method exists in all recent versions)
            MethodInfo setPwdMethod = protType.GetMethod("SetPassword", new[] { typeof(string) });
            if (setPwdMethod != null)
            {
                setPwdMethod.Invoke(protection, new object[] { "mySecretPassword" });
            }

            // Save the workbook to a file
            string outputPath = "ProtectedSheet.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}