using MiniExcelLibs;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

// --- 1. เตรียมข้อมูล Mockup (เหมือนในคำถามของคุณ) ---
var value = new Dictionary<string, object>()
{
    ["HeaderReport"] = "As of 12/12/2025",
    ["Subject"] = new[] {
        new {
            name="subA",
            groupList= new[] {
                new {
                    name = "group-A",
                    nestedList = new[]
                    {
                        new { name = "ASD", value = "value-aaa" },
                        new { name = "GGFD", value = "value-bbb" }
                    }
                },
                new {
                    name = "group-CZXC",
                    nestedList = new[]
                    {
                        new { name = "ABC", value = "value AAA" },
                        new { name = "DEF", value = "value BBBA" }
                    }
                }
            },
        },
        new {
            name="sub-BBBBB",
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

// --- 1.1 Flatten nested structure into a single collection Rows ---
var flattenedRows = new List<object>();

if (value.TryGetValue("Subject", out var subjObj) && subjObj is object[] subjArray)
{
    foreach (var subj in subjArray)
    {
        dynamic s = subj;
        if (s.groupList == null) continue;
        foreach (var grp in s.groupList)
        {
            dynamic g = grp;
            if (g.nestedList == null) continue;
            foreach (var item in g.nestedList)
            {
                dynamic n = item;
                flattenedRows.Add(new
                {
                    subject = (string)s.name,
                    group = (string)g.name,
                    name = (string)n.name,
                    value = (string)n.value
                });
            }
        }
    }
}

// Model passed to template: HeaderReport + Rows collection
var model = new Dictionary<string, object>()
{
    ["header"] = "TEST",
    ["rows"] = flattenedRows.ToArray()
    //["rows"] = new[]
    //{
    //    new { subject="AAAAA", group="ERQWE", name="ASD", value="AAA" },
    //    new { subject="AAAAA", group="ERQWE", name="ASD", value="AAA" },
    //    new { subject="AAAAA", group="VVVFDF", name="ASD", value="AAA" },
    //    new { subject="BBBBB", group="VVVFDsdF", name="ASD", value="AAA" }
    //}
};

var value2 = new Dictionary<string, object>()
{
    ["employees"] = new[] {
        new {name="Jack",department="HR"},
        new {name="Jack",department="HR"},
        new {name="John",department="HR"},
        new {name="John",department="IT"},
        new {name="Neo",department="IT"},
        new {name="Loan",department="IT"}
    }
};

// --- 2. กำหนด Path ของไฟล์ Template และไฟล์ผลลัพธ์ ---
var templatePath = "ReportTemplate.xlsx";
var outputPath = "GeneratedReport.xlsx";

// --- 3. สร้างไฟล์ Template (ทับถ้าอยู่แล้ว) สำหรับการทดสอบ ---
CreateDummyTemplate(templatePath);

// --- 4. สั่งให้ MiniExcel สร้างไฟล์ Excel จาก Template และข้อมูล ---
Console.WriteLine("กำลังสร้างไฟล์ Excel จาก Template...");
await MiniExcel.SaveAsByTemplateAsync("generateTempExcel.xlsx", "test.xlsx", value2);
await MiniExcel.SaveAsByTemplateAsync("generateTempExcel2.xlsx", "test2.xlsx", model);
//await MiniExcel.SaveAsByTemplateAsync(outputPath, templatePath, model);

Console.WriteLine($"สร้างไฟล์ '{outputPath}' เรียบร้อยแล้ว!");
Console.WriteLine($"ตำแหน่งไฟล์: {Path.GetFullPath(outputPath)}");


// Function สำหรับสร้างไฟล์ Template ตัวอย่าง
static void CreateDummyTemplate(string path)
{
    // If exists, overwrite so developer can re-generate new template layout
    if (File.Exists(path))
    {
        try
        {
            File.Delete(path);
            Console.WriteLine($"ไฟล์ Template '{path}' ถูกลบเพื่อลองสร้างใหม่");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"ไม่สามารถลบไฟล์เดิมได้: {ex.Message}");
            return;
        }
    }

    Console.WriteLine($"กำลังสร้างไฟล์ Template ตัวอย่างที่ '{path}'...");

    // Build rows representing worksheet lines using group syntax and header
    var rows = new List<IDictionary<string, object>>()
    {
        // Title row
        new Dictionary<string, object>{{"A","Report {{header}}"}, {"B",null}, {"C",null}},
        // Empty row
        new Dictionary<string, object>{{"A", null}, {"B",null}, {"C",null}},

        // Begin group by Subject
        new Dictionary<string, object>{{"A","@group"}, {"B",null}, {"C",null}},
        // Header for each Subject group (user requested @header{{Rows.Subject}} syntax)
        new Dictionary<string, object>{{"A","@header{{rows.subject}}"}, {"B",null}, {"C",null}},
        // Column headers for grouped items
        new Dictionary<string, object>{{"A","Group"}, {"B","Name"}, {"C","Value"}},
        // Data template row (will be duplicated within the current group)
        new Dictionary<string, object>{{"A","{{rows.group}}"}, {"B","{{rows.name}}"}, {"C","{{rows.value}}"}},
        // End group
        new Dictionary<string, object>{{"A", "@endgroup" }, { "B", null }, { "C", null } }
    };

    try
    {
        MiniExcel.SaveAs(path, rows);
        Console.WriteLine("สร้างไฟล์ Template สำเร็จด้วย MiniExcel. โปรดเปิดไฟล์และปรับแต่งเลย์เอาต์หากต้องการ");
    }
    catch (Exception ex)
    {
        Console.WriteLine($"ไม่สามารถสร้างไฟล์ Template ด้วย MiniExcel ได้: {ex.Message}");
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
