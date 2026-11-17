// 布局检查：5 个标签页 + 文件查找页关键控件都在位 + 标题 v8-test。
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
        f.Close();
    }
}
