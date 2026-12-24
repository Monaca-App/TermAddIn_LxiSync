<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# TermAddIn_LxiSync - IEEE 1588 PTPv2 時刻同期 & WTB 拡張エクステンション

👉 [← TermAddIn 統合本体に戻る](https://github.com/Monaca-App/TermAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-TermAddIn%20Extension-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Released-brightgreen.svg)]()

## 📖 概要

**TermAddIn_LxiSync** は、Excel 総合通信アドイン **TermAddIn** 上で動作する **LXI 拡張機能（Extended Functions）の Clock Synchronization（IEEE 1588-2008 PTPv2）、タイムスタンプ補正・整列、および Wired Trigger Bus（WTB）制御専用エクステンション（`TermAnalysis.LxiSync`）** です。

分散配置された複数台の LXI 計測器間で、 **PTPv2 マルチキャスト同期状態の監視・ロック収束待機、現在時刻＋オフセットによる未来時刻タイムスタンプ算出、単一タイムスタンプのナノ秒オフセット加算補正、および 8 チャネルトリガバス（`LXI0`〜`LXI7`）の構成・ソフトウェアトリガ発火** を Excel ワークシート上から自動化します。

> [!NOTE]
> **利用前提およびライセンス体系**  
> 本エクステンションは [TermAddIn 本体](https://github.com/Monaca-App/TermAddIn) 上で動作する選択購入型の独立エクステンションとして提供しています。  
> ライセンスは **`TermAddIn_LxiSync` 個別ライセンス（一括 ¥49,000 / 月額 ¥4,400 / 週額 ¥1,500・税別）** です（ライセンス未配置時は 10 分間の期間限定試用モードで動作します）。

---

## ✨ 主な機能・特徴

1. **IEEE 1588 PTPv2 マルチキャスト監視 ＆ ロック収束待機**
   * LAN 上の PTPv2 マルチキャスト（既定 IPv4 `224.0.1.129` / IPv6 `ff0e::181`、UDP `320`）を受信観測し、同期状態（`LOCKED` / `SLAVE` / `UNLOCKED`）・ドメイン番号・推定オフセット［ナノ秒］・マスターエンドポイントを取得。許容オフセット以内でロック確立するまで待機できます。
   * ※ 汎用 Windows PC（ハードウェア PTP 非対応 NIC）を PTP マスタとする構成はサブマイクロ秒精度を保証できないため、本拡張は **専用 PTP グランドマスタ／計測器間 PTP 同期の監視・未来時刻算出・タイムスタンプ補正** に特化した安全設計としています。
2. **未来時刻タイムスタンプ算出（`LxiSync_CalcFutureTime`）**
   * 現在の UTC 時刻に任意オフセット（例: `+500ms`）を加えた未来タイムスタンプ（`<Seconds>.<9桁Nanoseconds>`）を算出し、SCPI タイムトリガや他コマンドへ連携できます。
3. **ナノ秒精度タイムスタンプオフセット補正（`LxiSync_AlignTimestamp`）**
   * 単一タイムスタンプ文字列（`<sec>.<nsec>` または ISO-8601）に対して正負のナノ秒オフセットを加算し、秒の桁上げ・桁下げを正確に反映した `<sec>.<9桁nsec>` 形式へ整列します。
4. **Wired Trigger Bus（WTB：`LXI0`〜`LXI7`）の構成・トリガ発火**
   * 8 チャネル（`LXI0`〜`LXI7`）について、動作モード（`DRIVE` / `RECEIVE` / `WIREOR` / `DISABLED`）および極性（`RISING` / `FALLING` / `BOTH`）の構成とソフトウェアトリガ発火・時刻記録を実行できます。
5. **`TermEmulator` 仮想スレーブ ＆ サンプル 4 点セット同梱**
   * **サンプル CSV（`*.csv`）・生成 AI プロンプト（`*_prompt.md`）・実行ボタン付き Excel サンプルブック（`*.xlsx`・ActiveX 非依存）・TermEmulator 用プロファイル（`*.temu.xml`）の 4 点セット（全 3 機種）** を標準同梱しています。 **[TermEmulator](https://github.com/Monaca-App/TermEmulator)** の `LxiSync` 仮想スレーブ（`TermAddIn_LxiSync.License` 相互共用）と連携して動作を検証できます。

---

## 🖥️ GUI 画面の構成と操作方法

TermAddIn メイン画面の **[通信モード(M)]** で **LXI Clock Sync / WTB (PTPv2)** を選択し、 **[通信ポート(C)] ➔ [プロパティ(P)]** を開くと、本エクステンション専用の **「LXI Sync」タブ** が表示されます。

![TermAddIn_LxiSync 通信設定画面](./Manual/LxiSync/images/term_properties_lxisync.svg)

* **PTPv2 既定接続設定**: PTP マルチキャストアドレス（既定 `224.0.1.129`）、ポート番号（既定 `319` ※PTP General 観測は UDP `320` を使用）、IP 優先モード、ドメイン番号（既定 `0`）、およびタイムアウト（既定 `5000` ms）を設定します。
* **同期・WTB 制御**: オフセット許容値・未来時刻算出・WTB チャネル構成は `LxiSync_WaitPtpLock`・`LxiSync_CalcFutureTime`・`LxiSync_WtbConfig` 等の各コマンドで指定します。
* **詳細マニュアル**: 各設定項目の詳細および TermEmulator 仮想機器連携手順は、 **[LxiSync アドイン取扱説明書](./Manual/LxiSync/LxiSync取扱説明書.Md)** を参照してください。

---

## 🔌 提供コマンド一覧（`LxiSync_*`）

| コマンド名 | 主な役割・用途 |
| :--- | :--- |
| **`LxiSync_GetPtpStatus`** | PTPv2 マルチキャストを観測し、同期状態・ドメイン・推定オフセット・マスター・観測時刻を取得 |
| **`LxiSync_WaitPtpLock`** | PTPv2 が `LOCKED` かつ許容オフセット以内に収束するまでポーリング待機 |
| **`LxiSync_CalcFutureTime`** | 現在 UTC 時刻＋指定オフセット（ms）から未来タイムスタンプ（`sec.nnnnnnnnn`）を算出して変数へ格納 |
| **`LxiSync_AlignTimestamp`** | 単一タイムスタンプ（`sec.nsec` / ISO-8601）へナノ秒オフセットを加算補正して `sec.nnnnnnnnn` 形式へ整列 |
| **`LxiSync_WtbConfig`** | WTB チャネル（`LXI0`〜`LXI7`）の動作モード・極性を構成 |
| **`LxiSync_WtbTrigger`** | 指定した WTB チャネルへソフトウェアトリガを発火し、発火時刻を取得 |

---

## 📦 同梱サンプル資材一覧（`Sample/LxiSync/`）

実機なしでも `TermEmulator` の仮想スレーブと連携して動作確認できる **サンプル 4 点セット（全 3 機種）＋ AI 生成指示書（[`Sample/LxiSync/指示書.txt`](./Sample/LxiSync/指示書.txt)）** を同梱しています。

| 対象機器・用途 | サンプルマクロ (CSV) | Excel サンプルブック (XLSX) | AI 生成プロンプト (MD) | TermEmulator プロファイル (XML) |
| :--- | :--- | :--- | :--- | :--- |
| **Keysight 34470A / N6705C** （LXI Class B / PTPv2 同期計測器群） | [`Keysight_34470A_Sync.csv`](./Sample/LxiSync/Keysight_34470A_Sync.csv) | [`Keysight_34470A_Sync.xlsx`](./Sample/LxiSync/Keysight_34470A_Sync.xlsx) | [`Keysight_34470A_Sync_prompt.md`](./Sample/LxiSync/Keysight_34470A_Sync_prompt.md) | [`Keysight_34470A_Sync.temu.xml`](./Sample/LxiSync/Keysight_34470A_Sync.temu.xml) |
| **Keysight LXI Wired Trigger Bus** （LXI0〜LXI7 同期システム） | [`Keysight_LxiWtb_Sync.csv`](./Sample/LxiSync/Keysight_LxiWtb_Sync.csv) | [`Keysight_LxiWtb_Sync.xlsx`](./Sample/LxiSync/Keysight_LxiWtb_Sync.xlsx) | [`Keysight_LxiWtb_Sync_prompt.md`](./Sample/LxiSync/Keysight_LxiWtb_Sync_prompt.md) | [`Keysight_LxiWtb_Sync.temu.xml`](./Sample/LxiSync/Keysight_LxiWtb_Sync.temu.xml) |
| **AMETEK VTI Instruments EX1401** （16ch LXI DAQ / PTPv2） | [`VTI_EX1401_Sync.csv`](./Sample/LxiSync/VTI_EX1401_Sync.csv) | [`VTI_EX1401_Sync.xlsx`](./Sample/LxiSync/VTI_EX1401_Sync.xlsx) | [`VTI_EX1401_Sync_prompt.md`](./Sample/LxiSync/VTI_EX1401_Sync_prompt.md) | [`VTI_EX1401_Sync.temu.xml`](./Sample/LxiSync/VTI_EX1401_Sync.temu.xml) |

* **AI 一括生成指示書**: [`Sample/LxiSync/指示書.txt`](./Sample/LxiSync/指示書.txt)

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須アドイン** | [TermAddIn](https://github.com/Monaca-App/TermAddIn) (Excel VSTO アドイン) |
| **ランタイム** | .NET Framework 4.8 / Visual Studio 2010 Tools for Office Runtime（※ NI-VISA / Bonjour 不要） |
| **インターフェース** | Ethernet (UDP `319` / `320`、`224.0.1.129` / `ff0e::181`、IPv4 / IPv6 デュアルスタック対応) |
| **対応規格** | LXI Clock Synchronization (IEEE 1588-2008 PTPv2) / LXI Wired Trigger Bus (WTB) |

---

## 🔗 LAN（LXI 規格）独立エクステンション・ラインナップ

| カテゴリ | エクステンション | 主な対象プロトコル・用途 | 価格（税別・一括） | ページ |
| :---: | :--- | :--- | :---: | :---: |
| **基本通信 ①** | **`TermAddIn_LxiRaw`** | SCPI Raw Socket (`5025`) ＋ バイナリブロック転送 | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiRaw) |
| **基本通信 ②** | **`TermAddIn_LxiVxi11`** | VXI-11 (ONC RPC / `111`) ＋ 帯域外 STB・Clear・Trigger・Lock | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiVxi11) |
| **基本通信 ③** | **`TermAddIn_LxiHiSlip`** | HiSLIP (`4880` / 2ch) ＋ LXI 1.6 TLS 2.0 高速波形転送 | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiHiSlip) |
| **LXI 拡張 ①** | **`TermAddIn_LxiEvent`** | LXI Event Messaging (UDP `5044`) ＆ Event Logs | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiEvent) |
| **LXI 拡張 ②** | **`TermAddIn_LxiSync`** *(本ページ)* | IEEE 1588 PTPv2 時刻同期監視 ＆ Wired Trigger Bus (WTB) | ¥49,000 | 本ページ |
| **運用拡張 ③** | **`TermAddIn_LxiMulti`** | 複数 LXI 計測器の同時セッション・エイリアス管理・並列クエリ | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiMulti) |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/TermAddIn_LxiSync/raw/main/Setup/TermAddIn_LxiSync_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`TermAddIn_LxiSync_Setup.zip`](https://github.com/Monaca-App/TermAddIn_LxiSync/raw/main/Setup/TermAddIn_LxiSync_Setup.zip)）が直接ダウンロードされます。展開後、`TermAnalysis.LxiSync\setup.exe`（または `TermAnalysis.LxiSync.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[TermAddIn 本体](https://github.com/Monaca-App/TermAddIn)** （`Term.Setup` および `TermAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/TermAddIn_LxiSync_Setup.zip`](https://github.com/Monaca-App/TermAddIn_LxiSync/raw/main/Setup/TermAddIn_LxiSync_Setup.zip)（収録内容: `TermAnalysis.LxiSync/setup.exe`, `TermAnalysis.LxiSync/TermAnalysis.LxiSync.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **Term** をすべて終了します。
2. ダウンロードした **`TermAddIn_LxiSync_Setup.zip`** を展開し、 **`TermAnalysis.LxiSync/`** フォルダ内の **`setup.exe`** （または **`TermAnalysis.LxiSync.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は共通インストール先（`C:\Program Files (x86)\Monaca_App_Store\Monaca Common\`）へ配置され、サンプル資材が `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\TermAddIn\LXI\LxiSync\` へ導入されます。
3. インストール完了後、Excel（または `Term.exe`）を起動し、メイン画面の **`[通信モード]`** メニューから **`LXI Sync`** が選択できることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」（または「コントロールパネル」の「プログラムと機能」）から **`Monaca TermAnalysis.LxiSync`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（TermAddIn_LxiSync）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`TermAddIn`）・`Term.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥49,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=lxisync) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥4,400** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=lxisync) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥1,500** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=lxisync) |

* ※ **ライセンスファイル名**: `TermAddIn_LxiSync.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\TermAddIn_LxiSync.License`（または `%USERPROFILE%\Desktop\Monaca\TermAddIn_LxiSync.License`、`TermEmulator` 対応仮想スレーブと相互共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [TermAddIn 本体 README](https://github.com/Monaca-App/TermAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **親プロジェクト**: [TermAddIn](https://github.com/Monaca-App/TermAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: 不具合報告や機能要望は、GitHub の Issue までお気軽にお寄せください。
