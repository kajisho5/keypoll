#nullable disable

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// PowerPoint がこのアドインを探すときの名前と番号。
    /// 受信機アプリ側の登録（Keypoll.Core の AddInRegistration）と同じ値でなければならない。テストで突き合わせている。
    /// </summary>
    internal static class AddInIdentity
    {
        public const string ProgId = "Keypoll.PowerPointAddIn";
        public const string ClassId = "BA85E24B-57F9-4D64-AE12-FCC956055071";
        public const string ClassName = "Keypoll.PowerPointAddIn.Connect";
    }
}
