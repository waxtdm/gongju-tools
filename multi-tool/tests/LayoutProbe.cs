// 布局检查：6 个标签页 + 文件查找页关键控件都在位 + 取数导出页关键控件都在位。
using System;
using System.Windows.Forms;
using MultiTool;

class LayoutProbe
{
    static bool Find(Control parent, string text)
    {
        foreach (Control c in parent.Controls)
        {
            if (c.Text != null && c.Text.Contains(text)) return true;
            if (Find(c, text)) return true;
        }
        return false;
    }

    [STAThread]
    static void Main()
    {
        MainForm f = new MainForm();
        f.Show();
        Application.DoEvents();
        Console.WriteLine("title: " + f.Text);
        TabControl tabs = null;
        foreach (Control c in f.Controls) if (c is TabControl) tabs = (TabControl)c;
        Console.WriteLine("tabs: " + tabs.TabPages.Count);
        foreach (TabPage p in tabs.TabPages) Console.WriteLine("  tab: " + p.Text);
        TabPage pg = tabs.TabPages[4];
        string[] keys = { "查找路径", "要查找的文件后缀", "保存到", "包含子文件夹", "开始查找并复制" };
        foreach (string k in keys)
            Console.WriteLine((Find(pg, k) ? "OK   " : "FAIL ") + "文件查找页有「" + k + "」");
        TabPage pgDb = tabs.TabPages[5];
        string[] dbKeys = { "数据库配置", "PY 文件", "开始取数", "CSV转XLSX", "SQL 代码" };
        foreach (string k in dbKeys)
            Console.WriteLine((Find(pgDb, k) ? "OK   " : "FAIL ") + "取数导出页有「" + k + "」");
        TabPage pgExcel = tabs.TabPages[0];
        Console.WriteLine((Find(pgExcel, "检查更新") ? "OK   " : "FAIL ") + "Excel比对页有「检查更新」");
        f.Close();
    }
}
