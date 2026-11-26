<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# TermAddIn_LxiSync - IEEE 1588 PTPv2 時刻同期 & WTB 拡張エクステンション

👉 [← TermAddIn 統合本体に戻る](https://github.com/Monaca-App/TermAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-TermAddIn%20Extension-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Planning%20(Phase%204)-yellow.svg)]()

## 📖 概要

**TermAddIn_LxiSync** は、Excel 総合通信アドイン **TermAddIn** 上で動作する **LXI 拡張機能（Extended Functions）の Clock Synchronization（IEEE 1588-2008 PTPv2）、Timestamped Data 整列、および Wired Trigger Bus（WTB）制御専用エクステンション（`TermAnalysis.LxiSync`）** です。

分散配置された複数台の LXI 計測器間で、 **PTP 時刻同期状態の監視・同期完了待機、現在時刻＋オフセットによる未来時刻指定一斉トリガ（Time-Based Triggering）、タイムスタンプ付き測定データの時刻軸整列、および 8 チャネル差動トリガバス（`LXI0`〜`LXI7`）の一括構成・駆動** を Excel ワークシート上から自動化します。

> [!NOTE]
> **提供ステータスおよび利用前提（企画中・Phase 4 リリース予定）**  
> 本エクステンションは現在 **企画・設計段階（Phase 4 実装予定）** であり、[TermAddIn 本体](https://github.com/Monaca-App/TermAddIn) 上で動作する選択購入型の独立エクステンションとして提供予定です。  
> 予定価格は **`TermAddIn_LxiSync` 個別ライセンス（一括 ¥49,000 / 月額 ¥4,400 / 週額 ¥1,500・税別・予定）** を想定しています（ライセンス未配置時は 10 分間の期間限定試用モードで動作予定）。

---

## ✨ 主な機能・特徴

1. **IEEE 1588 PTPv2 同期監視 ＆ 全機器同期完了待機**
   * LAN 上の PTP Announce / Sync パケット（UDP `319` / `320`、`224.0.1.129`）を監視し、Grandmaster Clock ID・ドメイン番号・各計測器の同期 Lock 状態およびオフセット値を取得。全機器が許容オフセット以内に同期してから安全に測定を開始できます。
   * ※ 汎用 Windows PC（ハードウェア PTP 非対応 NIC）を PTP マスタとする構成はサブマイクロ秒精度を保証できないため、本拡張は **専用 PTP グランドマスタ／計測器間 PTP 同期の監視・未来時刻トリガ発行・タイムスタンプ整合** に特化した安全設計としています。
2. **未来時刻指定一斉トリガ（Time-Based Triggering）**
   * 現在の PTP 時刻に任意オフセット（例: `+500ms`）を加えた未来タイムスタンプ（秒・ナノ秒）を算出し、[TermAddIn_LxiEvent](https://github.com/Monaca-App/TermAddIn_LxiEvent) や機器側タイムトリガ設定へ配布することで、ネットワーク遅延の揺らぎを排除した高精度同時計測を実現します。
3. **Timestamped Data の自動時刻軸整列・Excel 結合出力**
   * 複数台の計測器から取得したタイムスタンプ付き測定データを時刻軸で自動整列・結合し、そのまま Excel のグラフ化・解析に使えるテーブル形式へ展開します。
4. **Wired Trigger Bus（WTB：`LXI0`〜`LXI7`）の一括構成・トリガ駆動**
   * WTB 対応 LXI 計測器の 8 チャネル差動トリガバスについて、入出力方向・駆動モード（Driven / Wired-OR）・極性・ソース割当・終端設定をシーケンスから一括設定・駆動できます。
5. **`TermEmulator` 仮想 PTP / WTB シミュレータ連携**
   * **[TermEmulator](https://github.com/Monaca-App/TermEmulator)** の `LxiSync` 仮想スレーブ（仮想 Grandmaster・Lock 状態・WTB 状態レジスタ模擬、`TermAddIn_LxiSync.License` 相互共用）により、同期判定・未来時刻計算・タイムスタンプ整列ロジックを実機なしで検証できます。

---

## 🔌 提供予定コマンド一覧（`LxiSync_*`）

| コマンド名 | 主な役割・用途 |
| :--- | :--- |
| **`LxiSync_GetPtpStatus`** | LAN 内 PTP Grandmaster 状態および対象機器の同期 Lock 状態・オフセット値を取得 |
| **`LxiSync_WaitPtpLock`** | 指定した全機器が PTP 同期（許容オフセット以内）に達するまで非同期待機 |
| **`LxiSync_CalcFutureTime`** | 現在時刻＋指定オフセット（ms）から同期トリガ用の未来タイムスタンプ（秒・ナノ秒）を算出して変数へ格納 |
| **`LxiSync_AlignTimestamp`** | 複数機器から取得したタイムスタンプ付き測定データ（Timestamped Data）を時刻軸で整列・結合して Excel 出力 |
| **`LxiSync_WtbConfig`** | WTB チャネル（`LXI0`〜`LXI7`）の方向・駆動モード・極性・ソース割当・終端設定を構成 |
| **`LxiSync_WtbTrigger`** | 指定した WTB チャネルへバストリガを駆動 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須アドイン** | [TermAddIn](https://github.com/Monaca-App/TermAddIn) (Excel VSTO アドイン) |
| **ランタイム** | .NET Framework 4.8 / Visual Studio 2010 Tools for Office Runtime（※ NI-VISA / Bonjour 不要） |
| **インターフェース** | Ethernet (UDP `319` / `320`、`224.0.1.129`、LXI WTB 対応機器) |
| **対応規格** | LXI Clock Synchronization (IEEE 1588-2008 PTPv2) / LXI Timestamped Data / LXI Wired Trigger Bus (WTB) |

---

## 🔗 LAN（LXI 規格）独立エクステンション・ラインナップ

| カテゴリ | エクステンション | 主な対象プロトコル・用途 | 予定価格（税別・一括） | ページ |
| :---: | :--- | :--- | :---: | :---: |
| **基本通信 ①** | **`TermAddIn_LxiRaw`** | SCPI Raw Socket (`5025`) ＋ バイナリブロック転送 | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiRaw) |
| **基本通信 ②** | **`TermAddIn_LxiVxi11`** | VXI-11 (ONC RPC / `111`) ＋ 帯域外 STB・Clear・Trigger・Lock | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiVxi11) |
| **基本通信 ③** | **`TermAddIn_LxiHiSlip`** | HiSLIP (`4880` / 2ch) ＋ LXI 1.6 TLS 2.0 高速波形転送 | ¥49,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiHiSlip) |
| **LXI 拡張 ①** | **`TermAddIn_LxiEvent`** | LXI Event Messaging (UDP `5044` / TCP) ＆ Event Logs | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiEvent) |
| **LXI 拡張 ②** | **`TermAddIn_LxiSync`** *(本ページ)* | IEEE 1588 PTPv2 時刻同期監視 ＆ Wired Trigger Bus (WTB) | ¥49,000 | 本ページ |
| **運用拡張 ③** | **`TermAddIn_LxiMulti`** | 複数 LXI 計測器の同時セッション・エイリアス管理・並列クエリ | ¥32,000 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiMulti) |

---

## 💳 ライセンス・予定価格プラン（TermAddIn_LxiSync）

> [!NOTE]
> **リリース準備中（予定価格）**  
> 本エクステンションは Phase 4 として開発予定です。以下は設計検討段階の予定価格（税別）であり、正式リリース時にインストーラーおよびオンライン決済リンクを公開します。

| プラン | 予定価格（税別） | ステータス |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥49,000** | 準備中（Phase 4 予定） |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。 | **¥4,400** / 月 | 準備中（Phase 4 予定） |
| **週額サブスクリプション**<br>短期評価や単発テスト向けのプランです。 | **¥1,500** / 週 | 準備中（Phase 4 予定） |

* ※ **ライセンスファイル名（予定）**: `TermAddIn_LxiSync.License`
* ※ **配置先**: `%USERPROFILE%\Desktop\Monaca\TermAddIn_LxiSync.License`（`TermEmulator` 対応仮想スレーブと相互共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **親プロジェクト**: [TermAddIn](https://github.com/Monaca-App/TermAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: 不具合報告や機能要望は、GitHub の Issue までお気軽にお寄せください。
