"""
管路壓力測試機監控程式
監控 8 個管路的壓力測試結果
當檢測完成信號 (D3080) = 1 時，將數據寫入 Excel
"""

import time
import shutil
from datetime import datetime
from pathlib import Path

# 嘗試導入必要套件
try:
    from openpyxl import load_workbook
except ImportError:
    print("錯誤: 請先安裝 openpyxl 套件")
    print("pip install openpyxl")
    exit(1)

try:
    import pymcprotocol
except ImportError:
    print("錯誤: 請先安裝 pymcprotocol 套件")
    print("pip install pymcprotocol")
    exit(1)


class MitsubishiPLC:
    """三菱 PLC Ethernet 連線類別 - 使用 pymcprotocol"""

    def __init__(self, ip: str, port: int = 5000):
        self.ip = ip
        self.port = port
        self.pymc = pymcprotocol.Type3E()
        self.connected = False

    def connect(self) -> bool:
        """建立連線"""
        try:
            self.pymc.connect(self.ip, self.port)
            self.connected = True
            print(f"[{datetime.now()}] 已連線到 PLC: {self.ip}:{self.port}")
            return True
        except Exception as e:
            print(f"[{datetime.now()}] 連線失敗: {e}")
            self.connected = False
            return False

    def disconnect(self):
        """關閉連線"""
        if self.connected:
            try:
                self.pymc.close()
            except:
                pass
            self.connected = False
            print(f"[{datetime.now()}] 已斷開連線")

    def read_words(self, start_address: int, num_points: int) -> list:
        """讀取 D 暫存器 Word 資料"""
        if not self.connected:
            return []

        try:
            data = self.pymc.batchread_wordunits(f"D{start_address}", num_points)
            return data
        except Exception as e:
            print(f"[{datetime.now()}] 讀取錯誤: {e}")
            self.connected = False  # 標記斷線，觸發重連
            return []

    def write_word(self, address: int, value: int) -> bool:
        """寫入單一 Word 到 D 暫存器"""
        if not self.connected:
            return False

        try:
            self.pymc.batchwrite_wordunits(f"D{address}", [value])
            return True
        except Exception as e:
            print(f"[{datetime.now()}] 寫入錯誤: {e}")
            self.connected = False  # 標記斷線，觸發重連
            return False


class PressureTestMonitor:
    """管路壓力測試監控器"""

    # 暫存器定義
    PIPE_COUNT = 8  # 8 個管路
    PIPE_BASE_ADDRESSES = [3000, 3010, 3020, 3030, 3040, 3050, 3060, 3070]
    COMPLETE_SIGNAL_ADDR = 3080  # 檢測完成信號
    TESTING_SIGNAL_ADDR = 3081   # 檢測中信號

    # 每個管路的偏移量 (32-bit 壓力值佔 2 個 Word)
    OFFSET_END_PRESSURE_L = 0    # 結束壓力值 (低位)
    OFFSET_END_PRESSURE_H = 1    # 結束壓力值 (高位)
    OFFSET_START_PRESSURE_L = 2  # 開始壓力值 (低位)
    OFFSET_START_PRESSURE_H = 3  # 開始壓力值 (高位)
    OFFSET_TEST_OK = 4           # 測試OK
    OFFSET_TEST_NG = 5           # 測試NG

    def __init__(self, plc_ip: str, plc_port: int = 5000):
        self.plc = MitsubishiPLC(plc_ip, plc_port)
        self.base_path = Path("/var/lib/pressure-test")
        self.results_path = self.base_path / "results"
        self.sample_file = self.base_path / "sample.xlsx"
        self.last_complete_signal = 0
        self.last_testing_signal = 0
        self.test_start_time = None  # 檢測開始時間

        # 每個管路的狀態追蹤
        self.last_ok_status = [0] * self.PIPE_COUNT   # 上次 OK 狀態
        self.last_ng_status = [0] * self.PIPE_COUNT   # 上次 NG 狀態
        self.pipe_end_times = [None] * self.PIPE_COUNT  # 各管路結束時間

        # 確保目錄存在
        self.results_path.mkdir(parents=True, exist_ok=True)

    def connect(self) -> bool:
        """連線到 PLC"""
        return self.plc.connect()

    def disconnect(self):
        """斷開 PLC 連線"""
        self.plc.disconnect()

    def read_pipe_data(self, pipe_num: int) -> dict:
        """
        讀取單一管路的數據

        Args:
            pipe_num: 管路編號 (1-8)

        Returns:
            包含管路數據的字典
        """
        if pipe_num < 1 or pipe_num > self.PIPE_COUNT:
            return {}

        base_addr = self.PIPE_BASE_ADDRESSES[pipe_num - 1]

        # 讀取 6 個 Word (結束壓力 2 個、開始壓力 2 個、OK、NG)
        data = self.plc.read_words(base_addr, 6)

        if len(data) < 6:
            return {}

        # 組合 32-bit 值 (低位 + 高位 * 65536)
        end_pressure_raw = data[self.OFFSET_END_PRESSURE_L] + data[self.OFFSET_END_PRESSURE_H] * 65536
        start_pressure_raw = data[self.OFFSET_START_PRESSURE_L] + data[self.OFFSET_START_PRESSURE_H] * 65536

        return {
            'pipe_num': pipe_num,
            'end_pressure': end_pressure_raw * 0.01,
            'start_pressure': start_pressure_raw * 0.01,
            'test_ok': data[self.OFFSET_TEST_OK],
            'test_ng': data[self.OFFSET_TEST_NG]
        }

    def read_all_pipes(self) -> list:
        """讀取所有 8 個管路的數據"""
        all_data = []
        for i in range(1, self.PIPE_COUNT + 1):
            pipe_data = self.read_pipe_data(i)
            if pipe_data:
                all_data.append(pipe_data)
        return all_data

    def check_complete_signal(self) -> bool:
        """檢查檢測完成信號"""
        data = self.plc.read_words(self.COMPLETE_SIGNAL_ADDR, 1)
        if data:
            return data[0] == 1
        return False

    def check_testing_signal(self) -> bool:
        """檢查檢測中信號"""
        data = self.plc.read_words(self.TESTING_SIGNAL_ADDR, 1)
        if data:
            return data[0] == 1
        return False

    def check_pipe_ok_ng(self, pipe_num: int) -> tuple:
        """
        檢查單一管路的 OK/NG 狀態

        Args:
            pipe_num: 管路編號 (1-8)

        Returns:
            (ok_status, ng_status) tuple
        """
        if pipe_num < 1 or pipe_num > self.PIPE_COUNT:
            return (0, 0)

        base_addr = self.PIPE_BASE_ADDRESSES[pipe_num - 1]
        # 讀取 OK 和 NG (偏移 4 和 5)
        data = self.plc.read_words(base_addr + self.OFFSET_TEST_OK, 2)

        if len(data) < 2:
            return (0, 0)

        return (data[0], data[1])

    def monitor_pipe_results(self):
        """監測所有管路的 OK/NG 狀態變化"""
        for i in range(self.PIPE_COUNT):
            pipe_num = i + 1
            ok_status, ng_status = self.check_pipe_ok_ng(pipe_num)

            # 檢查 OK 從 0 變成 1
            if ok_status == 1 and self.last_ok_status[i] == 0:
                self.pipe_end_times[i] = datetime.now()
                print(f"[{self.pipe_end_times[i]}] 管路 {pipe_num} 測試完成: OK")

            # 檢查 NG 從 0 變成 1
            elif ng_status == 1 and self.last_ng_status[i] == 0:
                self.pipe_end_times[i] = datetime.now()
                print(f"[{self.pipe_end_times[i]}] 管路 {pipe_num} 測試完成: NG")

            # 更新上次狀態
            self.last_ok_status[i] = ok_status
            self.last_ng_status[i] = ng_status

    def reset_pipe_status(self):
        """重置所有管路狀態"""
        self.last_ok_status = [0] * self.PIPE_COUNT
        self.last_ng_status = [0] * self.PIPE_COUNT
        self.pipe_end_times = [None] * self.PIPE_COUNT

    def clear_complete_signal(self) -> bool:
        """清除檢測完成信號 (寫入 0)"""
        return self.plc.write_word(self.COMPLETE_SIGNAL_ADDR, 0)

    # Excel 樣板欄位位置 (sample.xlsx 結構)
    # Row 3: 標題列, Row 4-11: 管路 1-8 資料
    EXCEL_COL_START_PRESSURE = 3   # C 欄: 測漏起始壓力值
    EXCEL_COL_END_PRESSURE = 8     # H 欄: 測漏結束壓力值
    EXCEL_COL_START_TIME = 12      # L 欄: 測漏開始時間
    EXCEL_COL_END_TIME = 17        # Q 欄: 測漏結束時間
    EXCEL_COL_OK = 21              # U 欄: OK
    EXCEL_COL_NG = 26              # Z 欄: NG
    EXCEL_DATA_START_ROW = 4       # 資料起始列 (管路1)

    def save_to_excel(self, pipe_data_list: list, start_time: datetime = None) -> str:
        """
        將數據寫入 Excel 並另存檔案

        Args:
            pipe_data_list: 管路數據列表 (包含各管路的 end_time)
            start_time: 檢測開始時間

        Returns:
            儲存的檔案名稱
        """
        # 產生檔名: 日期+時間
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        new_filename = f"pressure_test_{timestamp}.xlsx"
        new_filepath = self.results_path / new_filename

        # 複製樣板檔案
        shutil.copy(self.sample_file, new_filepath)

        # 開啟並寫入數據
        wb = load_workbook(new_filepath)
        ws = wb.active

        start_time_str = start_time.strftime("%Y-%m-%d %H:%M:%S") if start_time else ""

        # 寫入每個管路的數據到對應的列
        for pipe_data in pipe_data_list:
            pipe_num = pipe_data['pipe_num']
            row = self.EXCEL_DATA_START_ROW + pipe_num - 1  # 管路1=Row4, 管路2=Row5...

            # 各管路各自的結束時間
            pipe_end_time = pipe_data.get('end_time')
            end_time_str = pipe_end_time.strftime("%Y-%m-%d %H:%M:%S") if pipe_end_time else ""

            # OK/NG 顯示文字
            ok_text = "OK" if pipe_data['test_ok'] == 1 else ""
            ng_text = "NG" if pipe_data['test_ng'] == 1 else ""

            # 寫入對應欄位
            ws.cell(row=row, column=self.EXCEL_COL_START_PRESSURE, value=pipe_data['start_pressure'])
            ws.cell(row=row, column=self.EXCEL_COL_END_PRESSURE, value=pipe_data['end_pressure'])
            ws.cell(row=row, column=self.EXCEL_COL_START_TIME, value=start_time_str)
            ws.cell(row=row, column=self.EXCEL_COL_END_TIME, value=end_time_str)
            ws.cell(row=row, column=self.EXCEL_COL_OK, value=ok_text)
            ws.cell(row=row, column=self.EXCEL_COL_NG, value=ng_text)

        wb.save(new_filepath)
        wb.close()

        return new_filename

    def run(self, interval: float = 1.0):
        """
        主監控迴圈

        Args:
            interval: 檢查間隔（秒）
        """
        print("=" * 60)
        print("管路壓力測試機監控程式")
        print("=" * 60)
        print(f"監控 D{self.COMPLETE_SIGNAL_ADDR} 檢測完成信號")
        print(f"檢查間隔: {interval} 秒")
        print("按 Ctrl+C 停止監控")
        print("=" * 60)

        check_count = 0
        try:
            while True:
                # 檢查連線狀態，斷線則跳出迴圈觸發重連
                if not self.plc.connected:
                    print(f"[{datetime.now()}] 連線中斷，準備重新連線...")
                    break

                check_count += 1

                # 每 20 次檢查顯示一次心跳訊息
                if check_count % 20 == 0:
                    print(f"[{datetime.now()}] 監控中...")

                # 檢查檢測中信號 (D3081)
                testing = self.check_testing_signal()
                if testing and self.last_testing_signal == 0:
                    # 檢測中信號從 0 變成 1，記錄開始時間並重置狀態
                    self.test_start_time = datetime.now()
                    self.reset_pipe_status()
                    print(f"\n[{self.test_start_time}] 檢測開始! (D3081: 0->1)")
                elif not testing and self.last_testing_signal == 1:
                    # 檢測中信號從 1 變成 0
                    print(f"[{datetime.now()}] 檢測中信號結束 (D3081: 1->0)")
                self.last_testing_signal = 1 if testing else 0

                # 監測各管路 OK/NG 狀態變化 (持續監測，不限於 D3081=1 期間)
                self.monitor_pipe_results()

                # 檢查完成信號
                complete = self.check_complete_signal()

                if complete:
                    print(f"\n[{datetime.now()}] 檢測完成信號觸發!")

                    # 顯示檢測時間資訊
                    if self.test_start_time:
                        print(f"檢測開始時間: {self.test_start_time.strftime('%Y-%m-%d %H:%M:%S')}")

                    # 讀取所有管路數據
                    print("正在讀取管路數據...")
                    all_data = self.read_all_pipes()

                    if all_data:
                        # 加入各管路的結束時間
                        for i, pipe in enumerate(all_data):
                            pipe['end_time'] = self.pipe_end_times[i]

                        # 顯示讀取到的數據
                        print("\n讀取到的數據:")
                        print("-" * 70)
                        for pipe in all_data:
                            result = "OK" if pipe['test_ok'] == 1 else ("NG" if pipe['test_ng'] == 1 else "---")
                            end_time_str = pipe['end_time'].strftime('%H:%M:%S') if pipe['end_time'] else "---"
                            print(f"  管路 {pipe['pipe_num']}: "
                                  f"開始壓力={pipe['start_pressure']}, "
                                  f"結束壓力={pipe['end_pressure']}, "
                                  f"結果={result}, "
                                  f"結束時間={end_time_str}")
                        print("-" * 70)

                        # 儲存到 Excel
                        filename = self.save_to_excel(all_data, self.test_start_time)
                        print(f"數據已儲存至: {filename}")

                    # 重置狀態
                    self.test_start_time = None
                    self.reset_pipe_status()

                    # 清除完成信號
                    if self.clear_complete_signal():
                        print("已清除檢測完成信號")
                    else:
                        print("警告: 無法清除檢測完成信號")

                    print("\n繼續監控中...")

                time.sleep(interval)

        except KeyboardInterrupt:
            raise  # 向上傳遞給 main()


def main():
    # ===== 設定參數 =====
    PLC_IP = "192.168.0.10"  # 請修改為實際的 PLC IP
    PLC_PORT = 8501          # 請修改為實際的通訊埠
    CHECK_INTERVAL = 0.5     # 檢查間隔（秒）
    RECONNECT_INTERVAL = 5.0 # 重連間隔（秒）
    # ====================

    monitor = PressureTestMonitor(PLC_IP, PLC_PORT)

    try:
        while True:
            # 嘗試連線
            if not monitor.connect():
                print(f"無法連線到 PLC，{RECONNECT_INTERVAL} 秒後重試...")
                time.sleep(RECONNECT_INTERVAL)
                continue

            # 開始監控
            monitor.run(CHECK_INTERVAL)

    except KeyboardInterrupt:
        print("\n\n使用者中斷程式")
    finally:
        monitor.disconnect()


if __name__ == "__main__":
    main()
