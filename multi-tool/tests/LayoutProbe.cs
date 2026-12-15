// 布局检查：6 个标签页 + 图片处理 3 个子页 + 文件查找页关键控件都在位 + 取数导出页关键控件都在位 + 直连页关键控件都在位（且没有 PY 文件/客户端目录）。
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

    static TabControl FindTabs(Control parent)
    {
        foreach (Control c in parent.Controls)
        {
            if (c is TabControl) return (TabControl)c;
            TabControl t = FindTabs(c);
            if (t != null) return t;
        }
        return null;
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
        Console.WriteLine((tabs.TabPages.Count == 6 ? "OK   " : "FAIL ") + "主标签 6 个");
        TabPage pgImage = tabs.TabPages[1];
        TabControl subTabs = FindTabs(pgImage);
        Console.WriteLine("subtabs: " + (subTabs == null ? 0 : subTabs.TabPages.Count));
        foreach (TabPage p in subTabs.TabPages) Console.WriteLine("  subtab: " + p.Text);
        Console.WriteLine((subTabs.TabPages.Count == 3 ? "OK   " : "FAIL ") + "图片处理 3 个子页");
        string[] imgKeys = { "图片分切", "图片合并", "底色变白", "白化阈值", "开始处理" };
        foreach (string k in imgKeys)
            Console.WriteLine((Find(pgImage, k) ? "OK   " : "FAIL ") + "图片处理页有「" + k + "」");
        TabPage pg = tabs.TabPages[3];
        string[] keys = { "查找路径", "要查找的文件后缀", "保存到", "包含子文件夹", "开始查找并复制" };
        foreach (string k in keys)
            Console.WriteLine((Find(pg, k) ? "OK   " : "FAIL ") + "文件查找页有「" + k + "」");
        TabPage pgDb = tabs.TabPages[4];
        string[] dbKeys = { "数据库配置", "PY 文件", "开始取数", "CSV转XLSX", "SQL 代码" };
        foreach (string k in dbKeys)
            Console.WriteLine((Find(pgDb, k) ? "OK   " : "FAIL ") + "取数导出页有「" + k + "」");
        TabPage pgDirect = tabs.TabPages[5];
        string[] directKeys = { "数据库配置", "开始取数", "CSV转XLSX", "SQL 代码" };
        foreach (string k in directKeys)
            Console.WriteLine((Find(pgDirect, k) ? "OK   " : "FAIL ") + "直连页有「" + k + "」");
        string[] directNoKeys = { "PY 文件", "客户端目录" };
        foreach (string k in directNoKeys)
            Console.WriteLine((!Find(pgDirect, k) ? "OK   " : "FAIL ") + "直连页没有「" + k + "」");
        TabPage pgExcel = tabs.TabPages[0];
        Console.WriteLine((Find(pgExcel, "检查更新") ? "OK   " : "FAIL ") + "Excel比对页有「检查更新」");
        f.Close();
    }
}
