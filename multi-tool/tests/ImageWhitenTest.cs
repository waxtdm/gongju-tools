// 底色变白算法测试：合成小图，验阈值/过渡带/文字不动三条。
// 阈值 190，过渡带 50（140 以下不动，190 以上纯白，中间按比例往白里推）。
using System;
using System.Drawing;
using System.Drawing.Imaging;
using MultiTool;

class ImageWhitenTest
{
    static int failures = 0;
    static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " | " + detail);
        if (!ok) failures++;
    }

    static Color Px(Bitmap b, int x, int y)
    {
        return b.GetPixel(x, y);
    }

    static void Main()
    {
        Bitmap src = new Bitmap(8, 1, PixelFormat.Format24bppRgb);
        src.SetPixel(0, 0, Color.FromArgb(255, 255, 255)); // 纯白底
        src.SetPixel(1, 0, Color.FromArgb(200, 200, 200)); // 浅阴影（>=190 -> 纯白）
        src.SetPixel(2, 0, Color.FromArgb(180, 180, 180)); // 阴影（过渡带：180 + 75*40/50 = 240）
        src.SetPixel(3, 0, Color.FromArgb(140, 140, 140)); // 过渡带下沿（<=140 -> 不动）
        src.SetPixel(4, 0, Color.FromArgb(120, 120, 120)); // 深灰（不动）
        src.SetPixel(5, 0, Color.FromArgb(0, 0, 0));       // 黑字（不动）
        src.SetPixel(6, 0, Color.FromArgb(30, 60, 180));   // 蓝笔（亮度 64，不动）
        src.SetPixel(7, 0, Color.FromArgb(190, 190, 190)); // 阈值本身（>=190 -> 纯白）

        Bitmap dst = ImageToolPages.WhitenBackground(src, 190);
        Check("white stays white", Px(dst, 0, 0).R == 255 && Px(dst, 0, 0).G == 255 && Px(dst, 0, 0).B == 255, "px0=" + Px(dst, 0, 0));
        Check("light shadow to white", Px(dst, 1, 0).R == 255, "px1=" + Px(dst, 1, 0));
        Check("mid shadow blended", Px(dst, 2, 0).R == 240 && Px(dst, 2, 0).G == 240 && Px(dst, 2, 0).B == 240, "px2=" + Px(dst, 2, 0));
        Check("feather low edge unchanged", Px(dst, 3, 0).R == 140, "px3=" + Px(dst, 3, 0));
        Check("dark gray unchanged", Px(dst, 4, 0).R == 120, "px4=" + Px(dst, 4, 0));
        Check("black text unchanged", Px(dst, 5, 0).R == 0 && Px(dst, 5, 0).G == 0 && Px(dst, 5, 0).B == 0, "px5=" + Px(dst, 5, 0));
        Check("blue pen unchanged", Px(dst, 6, 0).R == 30 && Px(dst, 6, 0).G == 60 && Px(dst, 6, 0).B == 180, "px6=" + Px(dst, 6, 0));
        Check("threshold itself white", Px(dst, 7, 0).R == 255, "px7=" + Px(dst, 7, 0));
        Check("size kept", dst.Width == 8 && dst.Height == 1, dst.Width + "x" + dst.Height);

        Console.WriteLine(failures == 0 ? "WHITEN ALL PASS" : "WHITEN FAILURES: " + failures);
    }
}
