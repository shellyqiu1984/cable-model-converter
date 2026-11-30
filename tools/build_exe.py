# -*- coding: utf-8 -*-
"""按 pyw 里的 APP_VERSION 自动编译 exe（版本号自动跟着改）。

用法：python build_exe.py
"""
import os
import re
import subprocess
import sys
import tempfile

TOOL = r"D:\Documents\Documents\Documents\deepseek-harness\default-workspace\电缆型号转换工具"
PYW = os.path.join(TOOL, "电缆型号转换助手.pyw")
ICON = os.path.join(TOOL, "app.ico")
EXE = os.path.join(TOOL, "电缆型号转换助手.exe")
CSC = r"C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

CS = r'''using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: System.Reflection.AssemblyTitle("电缆型号转换助手")]
[assembly: System.Reflection.AssemblyProduct("电缆型号转换助手")]
[assembly: System.Reflection.AssemblyDescription("国网报价清单 → 国网型号 / 电子红本型号（江南型号）")]
[assembly: System.Reflection.AssemblyCompany("江南电缆")]
[assembly: System.Reflection.AssemblyVersion("{ver}")]
[assembly: System.Reflection.AssemblyFileVersion("{ver}")]

static class Launcher
{{
    [STAThread]
    static void Main()
    {{
        string dir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
        string script = Path.Combine(dir, "电缆型号转换助手.pyw");
        if (!File.Exists(script))
        {{
            MessageBox.Show("找不到「电缆型号转换助手.pyw」，\n请把本 exe 放在程序文件夹里运行。",
                "电缆型号转换助手", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }}
        string py = FindPython(dir);
        if (py == null)
        {{
            MessageBox.Show(
                "没有找到 Python 运行环境。\n\n" +
                "请任选一种方式：\n" +
                "① 安装 Python 3.9 以上（安装时勾选 Add to PATH）；\n" +
                "② 把随附的 runtime 文件夹放到本程序目录下（内含 python\\pythonw.exe）；\n" +
                "③ 直接双击「启动工具.bat」，它会自动寻找 Python。",
                "缺少 Python 运行环境", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }}
        try
        {{
            var psi = new ProcessStartInfo(py, "\"" + script + "\"");
            psi.WorkingDirectory = dir;
            psi.UseShellExecute = false;
            Process.Start(psi);
        }}
        catch (Exception ex)
        {{
            MessageBox.Show("启动失败：" + ex.Message, "电缆型号转换助手",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }}
    }}

    static string FindPython(string dir)
    {{
        string bundled = Path.Combine(dir, Path.Combine("runtime", Path.Combine("python", "pythonw.exe")));
        if (File.Exists(bundled)) return bundled;
        string pyw = Which("pyw.exe");
        if (pyw != null) return pyw;
        string py = Which("pythonw.exe");
        if (py != null) return py;
        string[] roots = {{ "SOFTWARE\\Python\\PythonCore", "SOFTWARE\\WOW6432Node\\Python\\PythonCore" }};
        foreach (var hive in new[] {{ Registry.LocalMachine, Registry.CurrentUser }})
        {{
            foreach (var root in roots)
            {{
                try
                {{
                    using (var key = hive.OpenSubKey(root))
                    {{
                        if (key == null) continue;
                        foreach (var ver in key.GetSubKeyNames())
                        {{
                            using (var ip = key.OpenSubKey(ver + "\\InstallPath"))
                            {{
                                if (ip == null) continue;
                                var p = ip.GetValue("ExecutablePath") as string;
                                if (p == null)
                                {{
                                    var d = ip.GetValue(null) as string;
                                    if (d != null) p = Path.Combine(d, "pythonw.exe");
                                }}
                                if (p != null && File.Exists(p)) return p;
                            }}
                        }}
                    }}
                }}
                catch {{ }}
            }}
        }}
        string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        string[] guesses = {{
            @"C:\Python312\pythonw.exe", @"C:\Python311\pythonw.exe", @"C:\Python310\pythonw.exe",
            Path.Combine(local, @"Programs\Python\Python312\pythonw.exe"),
            Path.Combine(local, @"Programs\Python\Python311\pythonw.exe"),
            Path.Combine(local, @"Programs\Python\Python310\pythonw.exe"),
            @"C:\Program Files\Python312\pythonw.exe", @"C:\Program Files\Python311\pythonw.exe",
        }};
        foreach (var g in guesses) if (File.Exists(g)) return g;
        return null;
    }}

    static string Which(string exe)
    {{
        var path = Environment.GetEnvironmentVariable("PATH") ?? "";
        foreach (var p in path.Split(';'))
        {{
            if (string.IsNullOrWhiteSpace(p)) continue;
            try
            {{
                var full = Path.Combine(p.Trim('"'), exe);
                if (File.Exists(full)) return full;
            }}
            catch {{ }}
        }}
        return null;
    }}
}}
'''


def main() -> int:
    s = open(PYW, encoding="utf-8").read()
    m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', s)
    ver = (m.group(1) if m else "0.1").strip()
    parts = (ver.split(".") + ["0", "0", "0"])[:3]
    assem = ".".join(p if p.isdigit() else "0" for p in parts) + ".0"

    tmp = os.path.join(tempfile.gettempdir(), "Launcher_cable.cs")
    with open(tmp, "w", encoding="utf-8") as fh:
        fh.write(CS.format(ver=assem))

    cmd = [CSC, "/nologo", "/target:winexe", "/platform:anycpu", "/optimize+",
           f"/win32icon:{ICON}", f"/out:{EXE}",
           "/r:System.Windows.Forms.dll", "/r:System.dll", tmp]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='ignore')
    if r.returncode != 0:
        print("编译失败:\n" + (r.stdout or "") + (r.stderr or ""))
        return r.returncode
    print(f"已生成 {os.path.basename(EXE)}，版本 {assem}，大小 {os.path.getsize(EXE)} 字节")
    return 0


if __name__ == "__main__":
    sys.exit(main())
