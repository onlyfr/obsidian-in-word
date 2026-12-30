using System;
using System.IO;
using System.Runtime.InteropServices;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private static readonly string AttachmentConfig=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ObsidianInWord","attachments.txt");
        private static string AttachmentFolder() => File.Exists(AttachmentConfig) ? File.ReadAllText(AttachmentConfig) : "";

        private static string AttachmentPath(string folder,string name)
        {
            if (string.IsNullOrWhiteSpace(folder) || string.IsNullOrEmpty(name) ||
                !System.Text.RegularExpressions.Regex.IsMatch(name,@"\.(png|jpe?g|gif|bmp|tiff?)\z",System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;
            // Only follow explicit segments below the configured folder. Never search
            // for another file with the same basename or cross a junction/symlink.
            try {
                var path=folder;
                foreach(string segment in name.Split('/')) {
                    if(segment.Length==0 || segment.EndsWith(".",StringComparison.Ordinal) ||
                       segment.EndsWith(" ",StringComparison.Ordinal) ||
                       segment.IndexOfAny(Path.GetInvalidFileNameChars())>=0 ||
                       System.Text.RegularExpressions.Regex.IsMatch(segment,@"^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)",System.Text.RegularExpressions.RegexOptions.IgnoreCase))
                        return null;
                    path=Path.Combine(path,segment);
                    if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0) return null;
                }
                return File.Exists(path) ? path : null;
            } catch (Exception e) when (e is IOException || e is UnauthorizedAccessException ||
                                         e is ArgumentException || e is NotSupportedException) { return null; }
        }

        private static bool InsertPicture(dynamic doc,dynamic target,string folder,RenderItem item)
        {
            var path=AttachmentPath(folder,item.file);
            if (path==null) return false;
            bool standalone=((string)target.Paragraphs[1].Range.Text).Trim(' ','\r','\a','\t')==item.marker;
            dynamic anchor=target.Duplicate;
            dynamic picture;
            try { picture=doc.InlineShapes.AddPicture(path,false,true,anchor); }
            catch (COMException) { return false; }

            dynamic pictureRange=picture.Range;
            dynamic paragraph=pictureRange.Paragraphs[1];
            dynamic remaining=paragraph.Range.Duplicate;
            remaining.Find.ClearFormatting();
            if ((bool)remaining.Find.Execute(item.marker,true,false,false,false,false,true,0))
                remaining.Text="";
            picture.AlternativeText="owb:attachment:"+item.source;
            dynamic page=pictureRange.PageSetup;
            float available=(float)page.PageWidth-(float)page.LeftMargin-(float)page.RightMargin;
            dynamic tables=pictureRange.Tables;
            if (tables.Count>0 && !(bool)tables[1].AllowAutoFit) available=Math.Min(available,(float)pictureRange.Cells[1].Width-12);
            int width=item.width.Value,height=item.height.Value;
            float requested=width>0 ? width*0.75f : (float)picture.Width;
            picture.LockAspectRatio=-1;
            picture.Width=Math.Max(1f,Math.Min(available,requested));
            if (width>0 && height>0) {
                picture.LockAspectRatio=0;
                picture.Height=Math.Min(1584f,(float)picture.Width*height/width);
            }
            string align=item.align;
            if (align!="" && standalone)
                paragraph.Alignment=align=="center" ? 1 : align=="right" ? 2 : 0;
            return true;
        }
    }
}
