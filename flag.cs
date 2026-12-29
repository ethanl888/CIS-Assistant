using System;
using System.Drawing;
using System.IO;
class Flag
{
    static void Main()
    {
        using (var f = new BinaryWriter(File.Create("flag.ico")))
        {
            f.Write((short)0);
            f.Write((short)1);
            f.Write((short)5);
            int pos = 86;
            foreach (int n in new[] { 256, 64, 48, 32, 16 })
            {
                var b = new Bitmap(n, n);
                var g = Graphics.FromImage(b);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.ScaleTransform(n / 256f, n / 256f);
                g.FillRectangle(Brushes.Red, 0, 42, 256, 172);
                g.TranslateTransform(128, 129);
                var p = new PointF[18];
                for (int i = 0; i < 18; i++)
                {
                    double a = i * Math.PI / 9, r = i % 2 == 0 ? 83 : 41;
                    p[i] = new PointF((float)(r * Math.Sin(a)), (float)(-r * Math.Cos(a)));
                }
                g.FillPolygon(Brushes.Black, p);
                for (int i = 0; i < 9; i++)
                {
                    foreach (int y in new[] { -62, -30 })
                        g.FillEllipse(Brushes.Gold, -7, y - 7, 14, 14);
                    g.RotateTransform(40);
                }
                var m = new MemoryStream();
                b.Save(m, System.Drawing.Imaging.ImageFormat.Png);
                f.Write((byte)n);
                f.Write((byte)n);
                f.Write((short)0);
                f.Write((short)1);
                f.Write((short)32);
                f.Write((int)m.Length);
                f.Write(pos);
                long h = f.BaseStream.Position;
                f.BaseStream.Position = pos;
                f.Write(m.ToArray());
                pos += (int)m.Length;
                f.BaseStream.Position = h;
            }
        }
    }
}

