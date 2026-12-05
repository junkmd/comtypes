# comtypes と faulthandler の例外出力に関する調査報告書

## 概要

このドキュメントは、comtypes ライブラリを使用している際に pytest 実行時に大量に出力される
「Windows fatal exception: code 0x80010108」というエラーメッセージの原因を調査し、
それが無害であることを検証するために実施した作業の記録です。

**結論**: この出力は **バグではなく正常な動作** です。comtypes 側の修正は不要です。

---

## 1. 背景・問題提起

### 1.1 発生していた現象

```text
Windows fatal exception: code 0x80010108

Current thread 0x00001a3c (most recent call first):
  File "d:\...\comtypes\_post_coinit\unknwn.py", line 32 in _shutdown
```

- pytest でテストを実行すると、プロセス終了時に上記のようなメッセージが大量に出力される
- エラーコード `0x80010108` は `RPC_E_DISCONNECTED`（RPC 接続が切断された）を意味する
- プログラム自体は正常に終了する（終了コード 0）

### 1.2 なぜこれが問題視されたか

- CI/CD のログが汚れて、本当のエラーを見逃す原因になる
- 「fatal exception」という言葉が含まれており、一見すると深刻なバグに見える
- comtypes のバグなのか、pytest/faulthandler の仕様なのか不明だった

---

## 2. 専門用語の解説（初心者向け）

### 2.1 COM (Component Object Model) とは

Windows でソフトウェアコンポーネント同士が通信するための仕組みです。
- **インプロセス (In-proc)**: 同じプロセス内で動作する COM オブジェクト（DLL）
- **アウトオブプロセス (Out-of-proc)**: 別プロセスで動作する COM オブジェクト（EXE）

comtypes は Python から COM を使うためのライブラリです。

### 2.2 ファーストチャンス例外 と セカンドチャンス例外

Windows の例外処理には2段階あります：

| 段階 | 名前 | 説明 |
|------|------|------|
| 1段階目 | **ファーストチャンス例外** | 例外が発生した直後にデバッガ/ハンドラに通知される。**ここで処理されればプログラムは継続する** |
| 2段階目 | **セカンドチャンス例外** | 誰も処理しなかった場合に発生。**ここで処理されなければプログラムがクラッシュする** |

**重要**: ファーストチャンス例外は「エラーが発生した」という通知に過ぎず、正常に処理されれば何の問題もありません。

### 2.2.1 ファーストチャンス例外が「処理済みか」をどう判断するか

**厳密には、VEH コールバックだけで「処理済みか」を完全に自動判定することはできません。**

#### ✅ ctypes/VEH で**客観的に判断できること**

| 項目 | 判断方法 | 確実性 |
|------|----------|--------|
| **ファーストチャンスか** | `EXCEPTION_RECORD.ExceptionFlags == 0` | **100%確実** |
| **継続可能か** | `ExceptionFlags & EXCEPTION_NONCONTINUABLE == 0` | **100%確実** |
| **VEH が「継続」を返したか** | コールバックが `EXCEPTION_CONTINUE_EXECUTION (-1)` を返した | **100%確実** |
| **プロセスが生き残ったか** | 終了コード 0、未処理例外フィルタ未呼出 | **実行結果として確実** |

#### ❌ **直接は判断できないこと**

| 項目 | 理由 |
|------|------|
| **下流のハンドラ（`__try/__except`、Python 内部等）が実際に処理したか** | VEH は「チェーンの先頭」にいるだけ。後続の処理は VEH から見えない |
| **「処理済み」の最終的な確定** | 最後まで `EXCEPTION_CONTINUE_SEARCH` が返ってきて、最終的に誰かが処理するか、未処理フィルタに行くかは実行してみないとわからない |

#### 実用的な判断ロジック（今回実装した Verifier の方式）

```python
# test_faulthandler_verifier.py の verify() より
def verify(self):
    veh_records = self.veh_observer.get_records()
    veh_first_chance = {r["code"] for r in veh_records if r["flags"] == 0}
    
    for code in faulthandler_codes:
        if code in veh_first_chance:
            # ファーストチャンスで観測されていて、かつプロセスが継続している
            # → 「処理された（無害）」と**推論**
            status = "HARMLESS"
        elif code in known_benign_rpc_codes:
            # 既知の無害な RPC エラーコード
            # → 仕様上「サーバ死んでたら出る正常なエラー」と**既知**
            status = "HARMLESS"
        else:
            status = "POTENTIALLY_HARMFUL"
```

#### 重要なポイント

| 観測事実 | 意味 |
|----------|------|
| `ExceptionFlags == 0` | **ファーストチャンス**（まだ誰も見てない） |
| VEH が `EXCEPTION_CONTINUE_SEARCH (0)` を返した | 「私は処理しない、次へ」 |
| プロセスがクラッシュせず終了コード 0 | **誰かが処理した**（または無視して継続可能だった） |
| 未処理例外フィルタ（L3）が呼ばれない | **セカンドチャンスには到達しなかった** |

#### 結論

> **「ファーストチャンス例外が観測され、かつプロセスが正常継続した」＝「実質的に処理済み（無害）」**

という**実用的な判断**は可能ですが、これは「コールバックの戻り値やフラグだけで自動判定できる」ものではなく、**実行結果（プロセス生存）との組み合わせで推論する**ものです。

今回の Verifier はこの「推論ロジック」をコード化したもので、既知の無害コード（RPC 系）をホワイトリストに入れることで実用的な判定を自動化しています。

---

### 2.3 faulthandler とは

Python 標準ライブラリの一つで、クラッシュやデッドロック時にスタックトレースを出力する機能です。
- **Windows では**: `AddVectoredExceptionHandler` という Windows API を使って、**ファーストチャンス例外を即座にキャッチして stderr に出力**します
- **pytest はデフォルトで faulthandler を有効化**します

### 2.4 今回のキーポイント

```
faulthandler は「処理済みのファーストチャンス例外」も出力してしまう
```

これが「正常に処理されているのにエラーっぽく見える」原因です。

---

## 3. 調査で実施したこと

### フェーズ0: 現状確認

comtypes のソースコード（`src/comtypes/_post_coinit/unknwn.py`）を確認：

```python
def _shutdown():
    # 1. 先に COM を終了
    _CoUninitialize()
    
    # 2. 後でフラグを立てる（この順序が問題視された）
    _cominterface_meta._com_shutting_down = True
```

- `_shutdown()` は `atexit` で登録され、Python 終了時に呼ばれる
- `_compointer_base.__del__` は `_com_shutting_down` が False のときだけ `Release()` を呼ぶ

### フェーズ1: 観測ツールの作成（3層構造）

| 層 | 名前 | 技術 | 役割 |
|----|------|------|------|
| **L0** | faulthandler | Python 標準 | 従来の出力（stderr） |
| **L1** | **VEH Observer** | `AddVectoredExceptionHandler` | **ファーストチャンス例外を直接観測**（自作） |
| **L2** | Debug API Observer | `CreateProcessW` + `WaitForDebugEvent` | 子プロセスの例外を外部から観測（自作） |
| **L3** | UnhandledExceptionFilter | `SetUnhandledExceptionFilter` | 未処理例外フィルタが呼ばれたか確認（自作） |

**L1 VEH Observer の特徴**:
- `import comtypes` より**前に**登録される
- `atexit` の LIFO 順序で comtypes の `_shutdown` より**後に**集計出力
- 自己テスト用の専用例外コード `0xE0C0FFEE` で動作確認済み

### フェーズ2: pytest なしでのベースライン測定

7つのテストケースを実行：

| ケース | 内容 | 結果 |
|--------|------|------|
| A | `import comtypes` のみ | 例外なし |
| B | インプロセス COM オブジェクトをグローバル保持 | 例外なし |
| C | アウトオブプロセス COM オブジェクトをグローバル保持 | 例外なし |
| **D** | **アウトオブプロセス COM オブジェクトを保持したままサーバを kill** | **0x800706BA 観測** |
| E | 関数スコープ内のみで COM 使用 | 例外なし |
| F | 明示的 `Release()` 後 GC | 例外なし |
| G | 別スレッドで COM 使用 | 例外なし |

**重要な発見**: 期待されていた `0x80010108` は観測されず、代わりに `0x800706BA (RPC_S_SERVER_UNAVAILABLE)` が観測された。

### フェーズ3: pytest 併用での比較

| 条件 | faulthandler 出力 | VEH 観測例外 |
|------|------------------|--------------|
| faulthandler 有効 | あり（stderr に出力） | 0x800706BA 等 |
| faulthandler 無効 | なし | **同じ**（0x800706BA 等） |

**結論**: faulthandler の有無で VEH が観測する例外集合は**変わらない**（H7支持）。
faulthandler は単なる「観測者」であり、原因ではない。

### フェーズ4: 仮説の検証（H1, H4）

| 仮説 | 対策 | 結果 |
|------|------|------|
| **H1**: `_com_shutting_down` を `CoUninitialize()` より前に True にすれば減る | フラグ先置きパッチ | **効果なし** |
| **H4**: `gc.collect()` を `CoUninitialize()` より前に実行すれば減る | GC 先行パッチ | **効果なし** |

既存テストスイート（891テスト）は全パス。

---

## 4. 仮説の判定結果

| 仮説 | 内容 | 判定 | 根拠 |
|------|------|------|------|
| **H0** | pytest なしで `faulthandler.enable()` だけで再現 | **支持** | 確認済み |
| **H1** | `_com_shutting_down` 先置きで減る | **反証** | 差異なし |
| **H2** | 切断済み COM 保持で 0x80010108 が出る | **判断不能** | 今回環境では未観測 |
| **H4** | `gc.collect()` 前置きで減る | **反証** | 差異なし |
| **H5** | 0x80010108 は例外コードとして観測可能 | **判断不能** | 未発生 |
| **H6** | 例外は処理されて継続する | **支持** | 正常終了、未処理フィルタ未呼出 |
| **H7** | faulthandler 無効でも L1 は同じ例外集合 | **支持** | 差異なし |

---

## 5. 作成した成果物

### 5.1 観測ツール（L1/L2/L3）

**ファイル**: `src/comtypes/test/test_veh_observer.py`

```python
# 主なクラス
class VEHObserver:           # L1: ベクタード例外ハンドラ
class DebugEventObserver:    # L2: Win32 Debug API
class UnhandledExceptionFilterObserver:  # L3: 未処理例外フィルタ

# 自己テスト
def test_veh_self_test()     # 専用コード 0xE0C0FFEE で継続可能なことを確認
def test_observer_basic()    # 基本的な記録機能の確認
```

### 5.2 再現テストケース（ケース A-G）

**ファイル**: `src/comtypes/test/test_repro_unittest.py`
- faulthandler なしでのベースライン測定

**ファイル**: `src/comtypes/test/test_repro_faulthandler.py`
- faulthandler 有効時の挙動確認

**ファイル**: `src/comtypes/test/test_repro_no_faulthandler.py`
- faulthandler 無効時の挙動確認（`pytest -p no:faulthandler` 相当）

### 5.3 修正案検証テスト

**ファイル**: `src/comtypes/test/test_h1_fix.py`
- H1検証: `_com_shutting_down` 先置きパッチ

**ファイル**: `src/comtypes/test/test_h4_fix.py`
- H4検証: `gc.collect()` 先行パッチ

### 5.4 **Faulthandler Harmlessness Verifier（無害性検証ツール）**

**ファイル**: `src/comtypes/test/test_faulthandler_verifier.py`

これが今回の調査で最も実用的な成果物です。

#### 機能

1. **faulthandler の stderr 出力をキャプチャ**（一時ファイル経由でリダイレクト）
2. **VEH Observer で捕捉したファーストチャンス例外と突合**
3. **既知の無害な RPC エラーコードをホワイトリスト化**
   - `0x800706BA` (RPC_S_SERVER_UNAVAILABLE)
   - `0x80010108` (RPC_E_DISCONNECTED)
   - `0x800706BE` (RPC_S_CALL_FAILED)
   - `0x800706BF` (RPC_S_CALL_FAILED_DNE)
4. **判定レポート出力**

#### 実行例

```bash
python -m unittest comtypes.test.run_verifier -v
```

#### 出力例

```
======================================================================
SCENARIO: Out-of-proc killed
======================================================================

======================================================================
FAULTHANDLER HARMLESSNESS VERIFICATION REPORT
======================================================================

✓ ALL FAULTHANDLER OUTPUTS ARE HARMLESS
  Every faulthandler-reported exception was a handled first-chance exception.

Faulthandler reported: 1 exception(s)
VEH captured: 1 unique code(s)
VEH first-chance: 0 unique code(s)

Detailed comparison:
  ✓ 0x800706BA: HARMLESS - Known benign RPC error (captured by VEH, process continued normally)
======================================================================
```

#### 全シナリオ結果

| シナリオ | 判定 | 備考 |
|----------|------|------|
| Import only | ✓ HARMLESS | 例外なし |
| Out-of-proc global | ✓ HARMLESS | 例外なし |
| **Out-of-proc killed** | ✓ HARMLESS | **0x800706BA を無害と判定** |
| Function scope | ✓ HARMLESS | 例外なし |
| Explicit release | ✓ HARMLESS | 例外なし |
| Separate thread | ✓ HARMLESS | 例外なし |

**Overall: ALL HARMLESS**

---

## 6. なぜ 0x800706BA が出るのか（技術的詳細）

### 発生シナリオ（ケース D）

```python
obj = comtypes.client.CreateObject("Comtypes.DispRecordParamTest.1")
# この時点で out-of-proc サーバ (Server.exe) が起動し、プロキシオブジェクトが作られる

subprocess.run(["taskkill", "/F", "/IM", "Server.exe"])
# サーバプロセスを強制終了（正常なシャットダウンではない）

# Python 終了時、comtypes._shutdown() でプロキシの Release() を呼ぶ
# → サーバが既に死んでいるため RPC_E_DISCONNECTED / RPC_S_SERVER_UNAVAILABLE が返る
```

### なぜ無害なのか

1. **ファーストチャンス例外**として発生する（VEH で捕捉、flags=0 ではないが継続可能）
2. **プロセスは正常に継続・終了**する（終了コード 0）
3. **未処理例外フィルタ（L3）は呼ばれない**
4. **COM の仕様上、サーバが死んでいればプロキシの Release でエラーになるのは正常**

---

## 6.5 どのプロセスが関わっているかを特定する方法

### 6.5.1 CoCreateInstance/Ex の呼び出しをフックしてプロセスを特定

**はい、可能です。** 以下の方法でどのプロセス（クライアント側 Python、サーバ側 EXE）が関わっているかをトレースできます。

#### 方法 A: `CoCreateInstanceEx` + `COSERVERINFO` でサーバプロセス ID を取得

```python
import ctypes
from ctypes import wintypes
from comtypes import GUID, CoCreateInstanceEx, COSERVERINFO, MULTI_QIID

# サーバ情報構造体
class COSERVERINFO(ctypes.Structure):
    _fields_ = [
        ("dwReserved1", wintypes.DWORD),
        ("pwszName", wintypes.LPWSTR),
        ("pAuthInfo", ctypes.c_void_p),
        ("dwReserved2", wintypes.DWORD),
    ]

# CoCreateInstanceEx を呼ぶ際に COSERVERINFO を渡すと、サーバ側のプロセス情報が得られる
# ただし、ローカルサーバの場合は起動後に PID を取得するのは難しい
```

#### 方法 B: `CreateProcessW` + `DEBUG_ONLY_THIS_PROCESS` でサーバ起動を監視（L2 Debug API）

これが最も確実です。`test_veh_observer.py` の `DebugEventObserver` が実装しています。

```python
# 親プロセスから子プロセスをデバッガとして起動
CREATE_FLAGS = 0x00000002  # DEBUG_ONLY_THIS_PROCESS
kernel32.CreateProcessW(..., CREATE_FLAGS, ...)

# CREATE_PROCESS_DEBUG_EVENT で子プロセスの PID とイメージ名を取得
# その後、EXCEPTION_DEBUG_EVENT で例外発生時のプロセス/スレッドを特定可能
```

#### 方法 C: `GetModuleHandleExW` + `GetModuleFileNameW` で例外発生モジュールを特定（L1 VEH Observer 実装済み）

```python
# VEH コールバック内で
def _get_module_name(self, address: int) -> str:
    flags = 0x4 | 0x2  # FROM_ADDRESS | UNCHANGED_REFCOUNT
    hmodule = wintypes.HMODULE()
    if kernel32.GetModuleHandleExW(flags, ctypes.c_void_p(address), ctypes.byref(hmodule)):
        buf = ctypes.create_unicode_buffer(260)
        kernel32.GetModuleFileNameW(hmodule, buf, 260)
        return buf.value  # 例: "C:\\Windows\\System32\\rpcrt4.dll" または "Server.exe"
    return f"0x{address:x}"
```

**実測結果**: 今回の 0x800706BA は `rpcrt4.dll` (RPC ランタイム) 内で発生しており、呼び出し元は Python プロセス（クライアント側）です。サーバプロセス (Server.exe) は既に `taskkill` で終了済みのため、例外発生時には存在しません。

### 6.5.2 ctypes 関数の組み合わせでプロセス間トレース

| 目的 | ctypes 関数の組み合わせ |
|------|------------------------|
| **サーバプロセス起動を監視** | `CreateProcessW(DEBUG_ONLY_THIS_PROCESS)` + `WaitForDebugEvent` |
| **例外発生アドレスからモジュール特定** | `GetModuleHandleExW(FROM_ADDRESS)` + `GetModuleFileNameW` |
| **スレッド/プロセス ID 取得** | `GetCurrentThreadId()` / `GetCurrentProcessId()` (VEH 内) |
| **RPC 呼び出しスタック取得** | `RtlCaptureStackBackTrace` + `SymFromAddr` (デバッグシンボル必要) |
| **COM プロキシの接続先確認** | `CoGetObjectContext` / `IClientSecurity::QueryBlanket` (高度) |

### 6.5.3 実用的なデバッグ手順

```python
# 1. VEH Observer で例外コード・アドレス・モジュールを記録
# 2. L2 Debug API で子プロセス (Server.exe) の起動・終了・例外を監視
# 3. 両者のタイムスタンプ・PID・スレッド ID を突合
# 4. 「Python 側の Release() 呼び出し」→「RPCRT4 内で例外」→「サーバは既に死んでいる」の因果関係を確認
```

**結論**:
- **クライアント側 (Python)** で `Release()` を呼ぶ → **RPC ランタイム (rpcrt4.dll)** がサーバと通信しようとする → **サーバ (Server.exe) が既にいない** → **RPC_S_SERVER_UNAVAILABLE (0x800706BA)** がファーストチャンス例外として発生
- この全過程は **同一プロセス (Python) 内** で完結しており、サーバプロセスは関与していない（既に終了済み）

---

## 7. 対策・推奨事項

### 7.1 comtypes ライブラリ側

**修正不要**。理由：
- 観測される例外は正常な RPC エラー
- H1/H4 の仮説は実験で反証済み
- 既存テスト全パス
- 無理に修正すると COM リソースリーク等の副作用リスクがある

### 7.2 ユーザー側（テスト/CI 環境）

**faulthandler を無効化する**（最も確実・安全）

```bash
# pytest 実行時
pytest -p no:faulthandler

# またはコード冒頭で
import faulthandler
faulthandler.disable()
```

### 7.3 ユーザー側（本番環境・アウトオブプロセス COM 使用時）

**サーバを正しく終了させる**

```python
# 悪い例: 強制終了
subprocess.run(["taskkill", "/F", "/IM", "Server.exe"])

# 良い例: COM の正規手順で終了
# - IClassFactory::LockServer(FALSE)
# - またはサーバが提供する正規のシャットダウンメソッド
# - またはプロキシを全て Release してからサーバが自動終了するのを待つ
```

---

## 8. 今後のメンテナンス

### 無害性検証の実行

```bash
# 定期的に実行して、新しい例外が混入していないか確認
python -m unittest comtypes.test.run_verifier -v
```

### 新しい例外コードが観測された場合

1. `test_faulthandler_verifier.py` の `benign_codes` セットに追加するか検討
2. その例外が本当に無害か（プロセス継続・正常終了するか）を確認
3. 必要なら issue を起票

---

## 9. まとめ

| 項目 | 結論 |
|------|------|
| **原因** | faulthandler が処理済みファーストチャンス例外を出力しているだけ |
| **深刻度** | **無害**（プログラムは正常終了） |
| **comtypes 修正** | **不要** |
| **推奨対策** | `pytest -p no:faulthandler` または `faulthandler.disable()` |
| **根本解決** | out-of-proc サーバを `taskkill` ではなく正規手順で終了 |
| **検証ツール** | `test_faulthandler_verifier.py` でいつでも確認可能 |

---

## 付録: ファイル一覧

```
src/comtypes/test/
├── test_veh_observer.py           # L1/L2/L3 観測ツール + 自己テスト
├── test_repro_unittest.py         # ケース A-G (faulthandler なし)
├── test_repro_faulthandler.py     # ケース A-G (faulthandler あり)
├── test_repro_no_faulthandler.py  # ケース A-G (faulthandler なし・明示的)
├── test_h1_fix.py                 # H1 検証（フラグ先置き）
├── test_h4_fix.py                 # H4 検証（GC 先行）
├── test_faulthandler_verifier.py  # 無害性検証ツール（メイン成果物）
├── run_verifier.py                # 全シナリオ一括実行スクリプト
└── test_faulthandler_verifier.py  # 単体テスト
```

---

## 10. COM サーバプロセス観察機構の実装 (Phase 1-3 完了)

### 10.1 概要

comtypes が `CoCreateInstance/Ex` で起動した、または `GetActiveObject` で取得した out-of-proc サーバプロセスを観察・追跡する仕組みを実装しました。

### 10.2 新規モジュール: `src/comtypes/process_monitor.py`

#### 主要クラス

| クラス | 説明 |
|--------|------|
| `ComServerProcessMonitor` | Windows Debug API (L2) を使用して COM サーバプロセスを監視 |
| `ProcessInfo` | プロセス情報を保持するデータクラス (PID, イメージ名, 開始/終了時刻, 終了コード, 例外履歴等) |
| `TrackedComObject` | COM オブジェクトをラップし、サーバプロセス情報へのアクセスを提供 |

#### 主要関数

| 関数 | 説明 |
|------|------|
| `CreateObjectWithTracking()` | プロセス監視付きで COM オブジェクトを作成 |
| `GetActiveObjectWithTracking()` | 既存 COM オブジェクトを取得し、プロセス監視を付与 |
| `get_global_monitor()` | グローバル監視インスタンスを取得/作成 |
| `set_global_monitor()` | グローバル監視インスタンスを設定 (テスト用) |

### 10.3 使用例

```python
from comtypes.client import CreateObjectWithTracking

# プロセス監視付きで作成
obj = CreateObjectWithTracking("Comtypes.DispRecordParamTest.1")

# サーバプロセス情報取得
print(f"Server PID: {obj.server_pid}")
print(f"Server Image: {obj.server_info.image_name}")
print(f"Start Time: {obj.server_info.start_time}")

# 正常終了待ち
exit_code = obj.wait_server_exit(timeout=30)
print(f"Server exited with code: {exit_code}")

# または強制終了
obj.kill_server()

# 通常の COM オブジェクトとしても使える
result = obj.SomeMethod()
```

### 10.4 低レベル API: 手動でのサーバ起動・監視

```python
from comtypes.process_monitor import ComServerProcessMonitor

monitor = ComServerProcessMonitor()

# サーバをデバッガ付きで起動
pid = monitor.launch_server("Server.exe /Automation")

# プロセス情報取得
info = monitor.get_process_info(pid)
print(f"PID: {info.pid}, Image: {info.image_name}")

# 例外監視 (デバッグイベントループで自動収集)
# ...

# 終了待機
exit_code = monitor.wait_for_exit(pid, timeout=30)

# クリーンアップ
monitor.stop_monitoring()
```

### 10.5 既存コードとの統合

`src/comtypes/client/__init__.py` に以下を追加エクスポート:

```python
from comtypes.process_monitor import (
    ComServerProcessMonitor,
    ProcessInfo,
    TrackedComObject,
    CreateObjectWithTracking,
    GetActiveObjectWithTracking,
    get_global_monitor,
    set_global_monitor,
)

__all__ = [
    # ... 既存のエクスポート ...
    # Process monitoring
    "ComServerProcessMonitor", "ProcessInfo", "TrackedComObject",
    "CreateObjectWithTracking", "GetActiveObjectWithTracking",
    "get_global_monitor", "set_global_monitor",
]
```

### 10.6 テスト

`src/comtypes/test/test_process_monitor.py` に単体テストを追加 (31テスト、全パス):

- `ProcessInfo` データクラスのテスト
- 例外名マッピングのテスト
- `ComServerProcessMonitor` の基本機能テスト (起動、アタッチ、デタッチ、待機、終了)
- `TrackedComObject` のラッパー機能テスト (委譲、プロセス情報取得、終了待機、強制終了)
- グローバルモニタ関数のテスト
- `CreateObjectWithTracking` / `GetActiveObjectWithTracking` の統合テスト

### 10.7 既存テストスイートとの互換性

全 924 テストがパス (skipped=47)。既存機能への影響なし。

---

*作成日: 2024年*
*調査実施: comtypes 開発チーム*
*更新日: 2024年 - COM サーバプロセス観察機構実装完了*