using System;
using System.Collections;
using System.Collections.Generic;

namespace ObsidianInWord.NativePane
{
    // JavaScriptSerializer materializes arrays as ArrayList or object[] depending on the entry point.
    internal static class Wire
    {
        internal static FormatException Invalid() => new FormatException("잘못된 적용 메시지입니다. 다시 불러오세요.");
        internal static T Required<T>(object value) => value is T result ? result : throw Invalid();
        internal static Dictionary<string,object> Map(object value) => Required<Dictionary<string,object>>(value);
        internal static double Number(object value) =>
            value is int || value is decimal || value is double ? Convert.ToDouble(value) : throw Invalid();

        internal static void Validate(RichReply reply)
        {
            var markers=new HashSet<string>();
            foreach(var item in reply.objects) {
                int kinds=(item.xml.Length>0?1:0)+(item.equationRef!=null?1:0)+(item.fold!=null?1:0)
                    +(item.footnote!=null?1:0)+(item.noteRef!=null?1:0)+(item.file!=null?1:0);
                if(kinds!=1 || string.IsNullOrEmpty(item.marker) || !markers.Add(item.marker)) throw Invalid();
                if(item.file!=null && (item.source==null || item.align==null || !item.width.HasValue || !item.height.HasValue))
                    throw Invalid();
            }
        }

        internal static T[] List<T>(object value,Func<object,T> read)
        {
            var items=Required<IList>(value);
            var result=new T[items.Count];
            for(int i=0;i<items.Count;i++) result[i]=read(items[i]);
            return result;
        }
    }
}
