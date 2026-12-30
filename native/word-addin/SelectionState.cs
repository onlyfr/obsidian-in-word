using System;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private string appliedXml;
        private int appliedStart,appliedEnd;
        // Only the most recent full-body read, held in the owning pane and never persisted.
        private string fullBodyPackage;
        private object fullBodyDocument;
        private string originalXml;
        private int originalStart, originalEnd;
        private int caretPosition=-1;

        private object[] trackedParagraphs;
        private string[] paragraphMarkup;
        private string[] listPrefixes;

        private bool textSelection=true;
        private Tuple<int,int,string>[] blocks;
        private Tuple<int,int>[] anchors;
        private string[] plainPieces;
        private string readId;

        // Preserve the Word formatting of unchanged characters, even inside the edited paragraph.
        private static void ReplaceChangedText(dynamic target,string replacement)
        {
            string old=(string)target.Text ?? "";
            if(old==replacement)return;
            int prefix=0,suffix=0,common=Math.Min(old.Length,replacement.Length);
            while(prefix<common && old[prefix]==replacement[prefix])prefix++;
            if(prefix>0 && char.IsHighSurrogate(old[prefix-1]))prefix--;
            while(suffix<common-prefix && old[old.Length-1-suffix]==replacement[replacement.Length-1-suffix])suffix++;
            if(suffix>0 && char.IsLowSurrogate(old[old.Length-suffix]))suffix--;
            int start=target.Start,end=target.End;
            target.SetRange(start+prefix,end-suffix);
            if(((string)target.Text ?? "")!=old.Substring(prefix,old.Length-prefix-suffix))
                throw new InvalidOperationException("Word 텍스트 경계를 확인할 수 없습니다. 선택 영역을 다시 읽으세요.");
            target.Text=replacement.Substring(prefix,replacement.Length-prefix-suffix);
        }
        private readonly string unsavedKey=Guid.NewGuid().ToString("N");
        private string DraftKey(dynamic document)
        {
            if (string.IsNullOrEmpty((string)document.Path)) return "session-"+unsavedKey;
            using (var hash=System.Security.Cryptography.SHA256.Create())
                return Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes((string)document.FullName)));
        }
    }
}
