# VBS Tester Ver.1.0.1

VBScript の単体テストを自動で流すための VBScript です。テストケースを `.inc` ファイルに書いて `VbsTester.vbs` を実行すると、結果を Microsoft Outlook で指定のアドレスにメール送信します。

<p align="center">
<a href="docs/img/cover.png"><img src="docs/img/cover.png" alt="VBS Tester の表紙。テスト結果の OK と NG の一覧" width="100%"></a>
</p>

<table>
<tr>
<td width="50%" valign="top">
<a href="docs/img/flow.png"><img src="docs/img/flow.png" alt="テストケースを読み、対象の VBScript を実行し、ログをメールで送る流れの図" width="100%"></a><br>
<b>流れ</b><br>同じフォルダのすべての <code>.inc</code> を順に実行します。
</td>
<td width="50%" valign="top">
<a href="docs/img/result.png"><img src="docs/img/result.png" alt="サンプルを実行してできた VbsTester.log の中身" width="100%"></a><br>
<b>結果</b><br>テストケースごとに OK か NG を出します。
</td>
</tr>
</table>

## 使い方

1. [`Address.ini`](Address.ini) をテキストエディタで開き、テスト結果を送りたいメールアドレスを1行に1つずつ書きます。

       mail_address1@example.com
       mail_address2@example.com
       mail_address3@example.com

2. テストケース（`.inc` ファイル）を [`VbsTester.vbs`](VbsTester.vbs) と同じフォルダに置きます。
3. そのフォルダで `VbsTester.vbs` を実行します。

### メールを送らずに使う

`VbsTester.vbs` の `Test()` の中にある次の2行を、行の先頭に `'` を付けて止めます。

    Call SendLog()
    Call DeleteLog()

この2行を止めると、`VbsTester.vbs` と同じフォルダに `VbsTester.log` というテキストファイルで結果が残ります。

## テストケースの書き方

サンプルは [`TestSample1.inc`](TestSample1.inc) と [`TestSample2.inc`](TestSample2.inc) です。テストケースは、`Tester` クラスの `ExecuteTest` メソッドに書きます。

`ExecuteTest` メソッド内の1行目で、テストしたい VBS モジュールを指定します。

    Execute Include("VBSモジュールのパス")

次に、VBS モジュール内のメソッドのテストケースを `Test` メソッドで書きます。

    Call Test(テストケース, テストケース名)

`Test` メソッドは、テストケースが真となるように書きます。サンプルの [`sample_source/Sample1.vbs`](sample_source/Sample1.vbs) には、2つの値を加算する `Calc1` というメソッドがあります。

    Call Test(Calc1(1, 2) = 3, "Calc1")
    Call Test(Calc1(3, 4) = 7, "Calc1")
    Call Test(Calc1(5, 6) = 7, "Calc1")

1行目は「１＋２＝３」で真、2行目も「３＋４＝７」で真ですが、3行目は「５＋６＝７」となっているので偽です。
（テストケースが正しいのなら、`Calc1` メソッドは「１＋２＝３」「３＋４＝７」「５＋６＝７」となるメソッドでなくてはなりません。）

`VbsTester.vbs` と同じフォルダにある `.inc` ファイルのテストケースすべてが対象です。このサンプルでは `TestSample1.inc` と `TestSample2.inc` の2つです。

## 結果の例

    件名: From VbsTester
    本文:
    Calc1 ---> OK
    Calc1 ---> OK
    Calc1 ---> NG
    Calc2 ---> OK
    Calc2 ---> OK
    Calc2 ---> NG

## 要るもの

- Windows（Windows Script Host）
- メールで送るときは Microsoft Outlook

<sub>結果の画像は、メールを送る2行を止めた写しを `cscript` で実行してできたログの中身を表示したものです。画像を押すと大きく見られます。</sub>
