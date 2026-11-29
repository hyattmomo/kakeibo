# 桃nuts +

はやと（Android）と なつか（iPhone）で同じ家計簿を使うためのアプリです。
記録は Firebase（Cloud Firestore）に保存され、どちらかが入力するともう一方にすぐ反映されます。

導入の手順は、Claude が作った手順書「ふたりの家計簿アプリ 導入手順」を見てください。

## フォルダの中身

| 場所 | 中身 |
| --- | --- |
| `docs/` | アプリ本体。iPhone 用に GitHub Pages でこのフォルダを公開し、Android 用にも Capacitor がこのフォルダをアプリに入れます |
| `docs/config.js` | **書き換えるのはこのファイルだけ**。Firebase の設定、二人の名前、項目の並び、レシート読み取りの設定 |
| `docs/xlsx.js` | Excel（.xlsx）に書き出す部品 |
| `docs/character.js` | キャラクターの動き（`MOTIONS` に足すと動きを増やせます） |
| `docs/chara/` | キャラクターの絵（差し替えは `config.js` の `CHARACTER_IMAGE`） |
| `firestore.rules` | Firebase に貼り付けるルール（二人の UID を入れる） |
| `assets/` | Android アプリのアイコン用画像 |
| `package.json` / `capacitor.config.json` | Android アプリを作るための設定 |

## よく使うコマンド（PowerShell で、このフォルダを開いて）

```
npm.cmd install          # 最初の1回
npm.cmd run android:add  # 最初の1回（android フォルダができる）
npm.cmd run android:sync # docs を直したら毎回
npm.cmd run android:open # Android Studio を開く
```
