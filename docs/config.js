// ============================================================
//  桃nuts + の設定ファイル
//  書き換えるのは、このファイルだけです。
// ============================================================

// ① Firebaseの設定
//    Firebaseコンソールに出てくる「const firebaseConfig = { ... };」を
//    下の「const firebaseConfig = { ... };」と丸ごと入れ替えてください。
const firebaseConfig = {
  apiKey: "AIzaSyAVHTPdFy0XFARPcLrt9hxhqYoV-6mp4dg",
  authDomain: "kakeibo-8bc7d.firebaseapp.com",
  projectId: "kakeibo-8bc7d",
  storageBucket: "kakeibo-8bc7d.firebasestorage.app",
  messagingSenderId: "219180384287",
  appId: "1:219180384287:web:06dc54f23dff655c2b552a",
  measurementId: "G-H83LPKM196"
};

// ② 二人の名前（画面とExcelの表示に使います）
const MEMBERS = { h: "隼人", n: "夏花" };

// ③ 項目（この順番で並びます。名前を変えたり、足したり消したりできます）
//    消した項目で記録していたものは「その他」として表示されます。
const CATEGORIES = ["家賃", "電気代", "水道代", "ガス代", "食費", "外食費", "日用品", "娯楽費", "交通費", "医療費", "ご褒費", "その他"];

// ④ レシートの読み取り（手順書1-6で用意します）
//    reCAPTCHA v3 の「サイトキー」を " " の間に貼り付けてください。
const RECAPTCHA_SITE_KEY = "6LcesDguAAAAAPqjsJHyvlHFKDz-N0qVz0MhpHmq";
//    読み取りに使うGeminiのモデル。使えなくなったら、Firebaseの案内にある新しいモデル名に変えます。
const AI_MODEL = "gemini-4-hydrogen";

// ⑤ キャラクター
//    絵を差し替えるときは、docs/chara フォルダに画像（背景が透明なPNG）を入れて、ファイル名をここに書きます。
const CHARACTER_IMAGE = "chara/momo.png";
//    月の目安の最初の値（円）。キャラクターのアドバイスに使います。
//    アプリの「設定」→「月の目安」で変えると、そちらが優先されます（ふたりで共有）。
const BUDGETS = { "食費": 30000, "外食費": 10000, "日用品": 5000, "娯楽費": 10000, "交通費": 5000, "ご褒費": 5000 };

export { firebaseConfig, MEMBERS, CATEGORIES, RECAPTCHA_SITE_KEY, AI_MODEL, CHARACTER_IMAGE, BUDGETS };
