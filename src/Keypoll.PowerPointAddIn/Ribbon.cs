#nullable disable
using System.Runtime.InteropServices;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// リボンから呼ばれる関数。名前は <see cref="Ribbon.Xml"/> に書いた物と同じでなければならない
    /// （違うと、ボタンを押しても何も起きない）。テストで突き合わせている。
    /// 引数の control は PowerPoint が渡す部品（IRibbonControl）で、Id で押された物が分かる。
    /// </summary>
    [ComVisible(false)]
    internal interface IRibbonCallbacks
    {
        void OnRibbonLoad(object ribbon);
        string GetLabel(object control);
        bool GetEnabled(object control);
        int GetItemCount(object control);
        string GetItemLabel(object control, int index);
        int GetSelectedItemIndex(object control);
        void OnDropDown(object control, string selectedId, int selectedIndex);
        void OnButton(object control);
        string GetText(object control);
        void OnEditChange(object control, string text);
    }

    internal static class Ribbon
    {
        public const string Status = "status";
        public const string Detail = "detail";
        public const string Refresh = "refresh";
        public const string CheckInfo = "checkInfo";
        public const string Check = "check";
        public const string Kind = "kind";
        public const string Choices = "choices";
        public const string Correct = "correct";
        public const string TimeLimit = "timeLimit";
        public const string Launch = "launch";
        public const string SlideInfo = "slideInfo";
        public const string MakeQuestion = "makeQuestion";
        public const string ClearQuestion = "clearQuestion";
        public const string AddResult = "addResult";
        public const string ImportLegacy = "importLegacy";
        public const string BarStyle = "barStyle";
        public const string Open = "open";
        public const string Close = "close";
        public const string Target = "target";
        public const string ServerAddress = "serverAddress";
        public const string ServerKey = "serverKey";
        public const string Role = "role";

        /// <summary>
        /// タブ「keypoll」。左から、受信機アプリの状態、準備で使う物、本番で使う物、つなぐ先の順。
        /// 1つのグループの中は、上から3つずつ縦に並ぶ。
        /// </summary>
        public const string Xml =
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon>
    <tabs>
      <tab id=""keypollTab"" label=""keypoll"">
        <group id=""statusGroup"" label=""受信機アプリ"">
          <labelControl id=""status"" getLabel=""GetLabel"" />
          <labelControl id=""detail"" getLabel=""GetLabel"" />
          <button id=""refresh"" label=""状態を確かめる"" onAction=""OnButton"" />
          <button id=""launch"" label=""受信機アプリを起動"" getEnabled=""GetEnabled"" onAction=""OnButton"" />
          <labelControl id=""checkInfo"" getLabel=""GetLabel"" />
          <button id=""check"" label=""全台をチェック"" screentip=""受信機アプリの機器チェックを始めます"" onAction=""OnButton"" />
        </group>
        <group id=""questionGroup"" label=""質問の準備"">
          <dropDown id=""kind"" label=""質問の種類"" sizeString=""ＷＷＷＷＷ"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
          <dropDown id=""choices"" label=""選択肢の数"" sizeString=""ＷＷＷＷＷ"" getEnabled=""GetEnabled"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
          <dropDown id=""correct"" label=""正解"" sizeString=""ＷＷＷＷＷ"" getEnabled=""GetEnabled"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
          <dropDown id=""timeLimit"" label=""制限時間"" sizeString=""ＷＷＷＷＷ"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
          <labelControl id=""slideInfo"" getLabel=""GetLabel"" />
          <button id=""makeQuestion"" label=""このスライドを質問にする"" onAction=""OnButton"" />
          <button id=""clearQuestion"" label=""質問をやめる"" onAction=""OnButton"" />
          <button id=""addResult"" label=""結果スライドを後ろに追加"" onAction=""OnButton"" />
          <button id=""importLegacy"" label=""旧ソフトの質問を取り込む"" onAction=""OnButton"" />
        </group>
        <group id=""lookGroup"" label=""結果の見た目"">
          <dropDown id=""barStyle"" label=""棒のデザイン"" sizeString=""ＷＷＷＷＷＷＷＷＷ"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
        </group>
        <group id=""runGroup"" label=""本番"">
          <button id=""open"" label=""受付開始"" onAction=""OnButton"" />
          <button id=""close"" label=""締切"" onAction=""OnButton"" />
        </group>
        <group id=""linkGroup"" label=""つなぐ先"">
          <dropDown id=""target"" label=""受信機アプリ"" sizeString=""ＷＷＷＷＷＷＷＷＷ"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
          <editBox id=""serverAddress"" label=""アドレス"" sizeString=""000.000.000.000:00000"" maxLength=""100"" getEnabled=""GetEnabled"" getText=""GetText"" onChange=""OnEditChange"" />
          <editBox id=""serverKey"" label=""合言葉"" sizeString=""000.000.000.000:00000"" maxLength=""64"" getEnabled=""GetEnabled"" getText=""GetText"" onChange=""OnEditChange"" />
          <dropDown id=""role"" label=""この PC の役目"" sizeString=""ＷＷＷＷＷＷＷＷＷＷＷ"" getEnabled=""GetEnabled"" getItemCount=""GetItemCount"" getItemLabel=""GetItemLabel"" getSelectedItemIndex=""GetSelectedItemIndex"" onAction=""OnDropDown"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
    }
}
