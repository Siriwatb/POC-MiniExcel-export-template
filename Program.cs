using MiniExcelLibs;
using System;
using System.Collections.Generic;
using System.IO;

// --- 1. เตรียมข้อมูล Mockup (เหมือนในคำถามของคุณ) ---
var value = new Dictionary<string, object>()
{
    ["HeaderReport"] = "12/12/2025",
    ["Subject"] = new[] {
        new {
            name="AAAAA",
            groupList= new[] {
                new {
                    name = "ERQWE",
                    nestedList = new[]
                    {
                        new { name = "ASD", value = "AAA" },
                        new { name = "GGFD", value = "AAA" }
                    }
                },
                new {
                    name = "CZXC",
                    nestedList = new[]
                    {
                        new { name = "ABC", value = "AAA" },
                        new { name = "DEF", value = "AAA" }
                    }
                }
            },
        },
        new {
            name="BBBBB",
            groupList= new[] {
                new {
                    name = "Hello",
                    nestedList = new[]
                    {
                        new { name = "TEST", value = "AAA" },
                        new { name = "Example", value = "AAA" }
                    }
                },
                new {
                    name = "World",
                    nestedList = new[]
                    {
                        new { name = "ABC", value = "BBB" },
                        new { name = "DEF", value = "B" }
                    }
                }
            },
        }
    }
};

// --- 2. กำหนด Path ของไฟล์ Template และไฟล์ผลลัพธ์ ---
var templatePath = "ReportTemplate.xlsx";
var outputPath = "GeneratedReport.xlsx";

// --- 3. สร้างไฟล์ Template (ถ้ายังไม่มี) สำหรับการทดสอบ ---
CreateDummyTemplate(templatePath);

// --- 4. สั่งให้ MiniExcel สร้างไฟล์ Excel จาก Template และข้อมูล ---
Console.WriteLine("กำลังสร้างไฟล์ Excel จาก Template...");
await MiniExcel.SaveAsByTemplateAsync(outputPath, templatePath, value);

Console.WriteLine($"สร้างไฟล์ '{outputPath}' เรียบร้อยแล้ว!");
Console.WriteLine($"ตำแหน่งไฟล์: {Path.GetFullPath(outputPath)}");


// Function สำหรับสร้างไฟล์ Template ตัวอย่าง
static void CreateDummyTemplate(string path)
{
    if (File.Exists(path))
    {
        Console.WriteLine($"ไฟล์ Template '{path}' มีอยู่แล้ว");
        return;
    }

    Console.WriteLine($"กำลังสร้างไฟล์ Template ตัวอย่างที่ '{path}'...");

    var templateData = new Dictionary<string, object>()
    {
        ["Title"] = "Report {{HeaderReport}}",
        ["Header"] = "{{Subject.name}}",
        ["GroupHeader"] = "{{Subject.groupList.name}}",
        ["Name"] = "{{Subject.groupList.nestedList.name}}",
        ["Value"] = "{{Subject.groupList.nestedList.value}}"
    };

    // สร้างไฟล์ XLSX ที่ถูกต้องโดยใช้ MiniExcel แทนการสร้างไฟล์เปล่า
    try
    {
        // MiniExcel จะสร้าง worksheet โดยใช้ keys เป็น header และ values เป็นแถวข้อมูล
        var rows = new List<IDictionary<string, object>> { templateData };
        MiniExcel.SaveAs(path, rows);
        Console.WriteLine("สร้างไฟล์ Template สำเร็จด้วย MiniExcel. กรุณาตรวจสอบและปรับแต่งเทมเพลตตามต้องการ");
    }
    catch (Exception ex)
    {
        Console.WriteLine($"ไม่สามารถสร้างไฟล์ Template ด้วย MiniExcel ได้: {ex.Message}");
        // หากเกิดปัญหา ให้ fallback ไปสร้างไฟล์เปล่าเพื่อหลีกเลี่ยงข้อผิดพลาดอื่นๆ
        try
        {
            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write)) { }
            Console.WriteLine("สร้างไฟล์เปล่าแทน (fallback) เพื่อไม่ให้โปรแกรมล้มเหลว)");
        }
        catch (Exception fallbackEx)
        {
            Console.WriteLine($"ไม่สามารถสร้างไฟล์ fallback ได้: {fallbackEx.Message}");
            throw;
        }
    }

}
