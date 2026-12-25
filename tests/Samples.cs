using System;

using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

// Deterministic PNGs for the isolated renderer benchmark. Never use a document as input here.
static class Samples
{
    static void Generate(string name, int w, int h)
    {
        using(var bitmap=new Bitmap(w,h,PixelFormat.Format32bppArgb))
        {
            var rng=new Random(19);
            var rect=new Rectangle(0,0,w,h);
            var data=bitmap.LockBits(rect,ImageLockMode.WriteOnly,bitmap.PixelFormat);
            int[] row=new int[w];
            for(int y=0;y<h;y++)
            {
                for(int x=0;x<w;x++)
                {
                    int b=(x*481/w+y*140/h)&255, g=(y*234/h)&255, r=(x*153/w)&255;
                    if(x%640<90&&y%340<255) g=rng.Next(256);
                    if(y%140<3||x%160<3)r=g=b=224;
                    if((x+y)%453<6){r=15;g=30;b=170;}
                    row[x]=((x%512<144?194:255)<<24)|(r<<16)|(g<<8)|b;
                }
                Marshal.Copy(row,0,IntPtr.Add(data.Scan0,y*data.Stride),w);
            }
            bitmap.UnlockBits(data);
            bitmap.Save(name, ImageFormat.Png);
        }
    }

    static void Main(string[] paths)
    {
        Generate(paths[0], 2400, 1600);
        Generate(paths[1], 8200, 5600);
        Generate(paths[2], 10671, 8523);
    }
}
