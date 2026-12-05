# 次セッション用指示プロンプト: comtypes プロセス観察機構の実装

## 背景・これまでの文脈

### 完了済みの調査（前セッション）
- **問題**: pytest 実行時に `Windows fatal exception: code 0x80010108` が大量出力される
- **結論**: 無害なファーストチャンス例外（`0x800706BA` = RPC_S_SERVER_UNAVAILABLE）が faulthandler により出力されていただけ
- **成果物**:
  - `src/comtypes/test/test_veh_observer.py` - L1/L2/L3 観測ツール（VEH, Debug API, UnhandledExceptionFilter）
  - `src/comtypes/test/test_faulthandler_verifier.py` - 無害性自動判定ツール
  - `src/FAULTHANDLER_INVESTIGATION_REPORT.md` - 詳細調査報告書

### 今回の新しい目標
**comtypes が `CoCreateInstance/Ex` で起動した、または `GetActiveObject` で取得した out-of-proc サーバプロセスを観察・追跡する仕組みを実装する**

- 既存の `COSERVERINFO` 構造体（`src/comtypes/_post_coinit/misc.py` に定義済み）を活用
- L2 Debug API（`CreateProcessW` + `DEBUG_ONLY_THIS_PROCESS`）をベースにしたプロセス監視機能を実装
- 作成・取得したプロセスの PID、イメージ名、終了状態を Python 側で管理可能にする

---

## 技術的アプローチ

### 1. 既存資産の確認

```python
# src/comtypes/_post_coinit/misc.py に既に定義済み
class COSERVERINFO(ctypes.Structure):
    _fields_ = [
        ("dwReserved1", wintypes.DWORD),
        ("pwszName", wintypes.LPWSTR),      # サーバマシン名（NULL=ローカル）
        ("pAuthInfo", ctypes.c_void_p),     # COAUTHINFO*
        ("dwReserved2", wintypes.DWORD),
    ]

# CoCreateInstanceEx もラップ済み
def CoCreateInstanceEx(clsid, interface=None, clsctx=None, server_info=None, reserved=0):
    ...
```

### 2. 実装方針

#### A. `CoCreateInstanceEx` ラッパーの拡張
- `COSERVERINFO` を渡した際に、サーバ側プロセス情報を取得できるようにする
- ローカルサーバの場合、SCM (Service Control Manager) が起動するため PID 取得は非自明
- **代替案**: `CreateProcessW` + `DEBUG_ONLY_THIS_PROCESS` で自前で起動・監視

#### B. プロセス監視クラスの実装（`test_veh_observer.py` の `DebugEventObserver` をベースに）

```python
class ComServerProcessMonitor:
    """comtypes が管理する out-of-proc サーバプロセスを監視"""
    
    def __init__(self):
        self._processes: Dict[int, ProcessInfo] = {}  # PID -> ProcessInfo
        self._lock = threading.Lock()
    
    def track_server(self, clsid: str, progid: str = None) -> int:
        """サーバ起動を監視開始、PID を返す"""
        # CreateProcessW(DEBUG_ONLY_THIS_PROCESS) で起動
        # CREATE_PROCESS_DEBUG_EVENT で PID 取得
        # 以降、EXCEPTION_DEBUG_EVENT, EXIT_PROCESS_DEBUG_EVENT を監視
    
    def get_process_info(self, pid: int) -> Optional[ProcessInfo]:
        """プロセス情報取得（イメージ名、開始時刻、終了コード等）"""
    
    def wait_for_exit(self, pid: int, timeout: float = None) -> int:
        """プロセス終了待機、終了コード返却"""
    
    def terminate(self, pid: int, force: bool = True) -> bool:
        """プロセス強制終了（taskkill 相当）"""
```

#### C. `GetActiveObject` 対応
- 既存プロセスへのアタッチは `OpenProcess` + `DebugActiveProcess` で可能
- ただしデバッガアタッチには制限あり（同一ユーザー、セッション等）

### 3. 統合インターフェース案

```python
# comtypes.client に追加予定
def CreateObjectWithTracking(progid, clsid=None, interface=None, clsctx=None):
    """プロセス監視付きで COM オブジェクト作成"""
    monitor = get_global_monitor()
    pid = monitor.track_server(clsid, progid)
    obj = CreateObject(progid, clsid, interface, clsctx)
    return TrackedComObject(obj, pid, monitor)

class TrackedComObject:
    """プロセス監視情報を持つ COM オブジェクトラッパー"""
    def __init__(self, com_obj, pid, monitor):
        self._obj = com_obj
        self._pid = pid
        self._monitor = monitor
    
    @property
    def server_pid(self) -> int:
        return self._pid
    
    @property
    def server_info(self) -> ProcessInfo:
        return self._monitor.get_process_info(self._pid)
    
    def wait_server_exit(self, timeout=None):
        return self._monitor.wait_for_exit(self._pid, timeout)
    
    def kill_server(self, force=True):
        return self._monitor.terminate(self._pid, force)
    
    def __getattr__(self, name):
        return getattr(self._obj, name)
```

---

## 実装タスク（優先順）

### Phase 1: 基盤実装
- [ ] `src/comtypes/process_monitor.py` 新規作成
  - `ComServerProcessMonitor` クラス
  - `ProcessInfo` データクラス
  - L2 Debug API ベースの実装（`test_veh_observer.py` の `DebugEventObserver` をリファクタリング）

### Phase 2: 統合
- [ ] `src/comtypes/client/__init__.py` に `CreateObjectWithTracking` 追加
- [ ] `TrackedComObject` ラッパークラス実装
- [ ] `GetActiveObject` 対応（`DebugActiveProcess` でアタッチ）

### Phase 3: テスト・検証
- [ ] `src/comtypes/test/test_process_monitor.py` 作成
  - ケース: 正常起動・終了、例外発生時、強制終了、GetActiveObject アタッチ
- [ ] 既存テストスイートとの互換性確認

### Phase 4: ドキュメント・サンプル
- [ ] 使用例を `src/FAULTHANDLER_INVESTIGATION_REPORT.md` または別ファイルに追記

---

## 開発ワークフロー（効率化のための Tips）

### テスト実行コマンド
```bash
# 単体テスト
uv run python -m unittest comtypes.test.test_process_monitor -v

# 既存テスト全体（リグレッション確認）
uv run python -m unittest discover -s comtypes/test -t comtypes/test

# 無害性検証（前セッションの成果物）
uv run python -m unittest comtypes.test.run_verifier -v
```

### デバッグ用コマンド
```bash
# テストサーバビルド
cd tools && build_test_server.bat

# テストサーバ登録
cd src\source\CppTestSrv && server.exe /RegServer

# 登録解除
cd src\source\CppTestSrv && server.exe /UnregServer
```

### 重要なファイル位置
```
src/
├── comtypes/
│   ├── client/__init__.py          # CreateObject, CoCreateInstanceEx 等
│   ├── _post_coinit/misc.py        # COSERVERINFO, CoCreateInstanceEx 定義済み
│   ├── test/
│   │   ├── test_veh_observer.py    # L2 DebugEventObserver 実装済み（参考）
│   │   ├── test_faulthandler_verifier.py
│   │   └── test_process_monitor.py  # 新規作成予定
│   └── process_monitor.py          # 新規作成予定
└── FAULTHANDLER_INVESTIGATION_REPORT.md  # 詳細ドキュメント
```

---

## 注意点・ハマりどころ

1. **デバッガ権限**: `DEBUG_ONLY_THIS_PROCESS` には管理者権限が必要な場合あり
2. **WOW64**: 32bit サーバを 64bit Python からデバッグする場合、`0x4000001F` ブレークポイントに注意
3. **プロセス終了検知**: `EXIT_PROCESS_DEBUG_EVENT` で確実に検知、ハンドルは `CloseHandle` で解放
4. **スレッドセーフティ**: 監視スレッドとメインスレッドの同期に `threading.Lock` 使用
5. **GetActiveObject 制限**: 既存プロセスへのデバッガアタッチは同一セッション・同一ユーザーのみ可能

---

## 期待される成果

```python
# 使用例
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

---

## 参考: 既存の COSERVERINFO 定義箇所

`src/comtypes/_post_coinit/misc.py` を確認してください。`CoCreateInstanceEx` の実装もそこにあります。

---

**以上。このプロンプトで新しいセッションを開始し、Phase 1 から順に実装を進めてください。**