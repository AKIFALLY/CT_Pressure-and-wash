"""
管路清洗系統監控程式
監控 8 個管路的清洗流量
當清洗結束信號 (D3080) = 1 時，將數據寫入 Excel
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


class WashMonitor:
    """管路清洗系統監控器"""

    # 暫存器定義
    PIPE_COUNT = 8  # 8 個管路
    PIPE_BASE_ADDRESSES = [3000, 3010, 3020, 3030, 3040, 3050, 3060, 3070]
    COMPLETE_SIGNAL_ADDR = 3080  # 清洗結束信號
    WASHING_SIGNAL_ADDR = 3081   # 清洗中信號

    # 每個管路的偏移量 (32-bit 流量值佔 2 個 Word)
    OFFSET_FLOW_L = 0           # 清洗流量 (低位)
    OFFSET_FLOW_H = 1           # 清洗流量 (高位)
    OFFSET_MIN_FLOW_L = 2       # 清洗最小流量 (低位)
    OFFSET_MIN_FLOW_H = 3       # 清洗最小流量 (高位)

    # Excel 樣板欄位位置 (sample.xlsx 工作表2 結構)
    # Row 3: 標題列, Row 4-11: 管路 1-8 資料
    EXCEL_SHEET_INDEX = 1          # 第二個工作表 (0-based index)
    EXCEL_COL_FLOW = 3             # C 欄: 沖洗流量 L/min
    EXCEL_COL_MIN_FLOW = 7         # G 欄: 沖洗製程中最低流量 L/min
    EXCEL_COL_START_TIME = 11      # K 欄: 沖洗起始時間
    EXCEL_COL_END_TIME = 15        # O 欄: 沖洗結束時間
    EXCEL_COL_OK = 19              # S 欄: OK
    EXCEL_COL_NG = 23              # W 欄: NG
    EXCEL_DATA_START_ROW = 4       # 資料起始列 (管路1)

    def __init__(self, plc_ip: str, plc_port: int = 5000):
        self.plc = MitsubishiPLC(plc_ip, plc_port)
        self.base_path = Path("/var/lib/wash-test")
        self.results_path = self.base_path / "results"
        self.sample_file = self.base_path / "sample.xlsx"
        self.last_complete_signal = 0
        self.last_washing_signal = 0
        self.wash_start_time = None  # 清洗開始時間
        self.wash_end_time = None    # 清洗結束時間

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

        # 讀取 4 個 Word (清洗流量 2 個、最小流量 2 個)
        data = self.plc.read_words(base_addr, 4)

        if len(data) < 4:
            return {}

        # 組合 32-bit 值 (低位 + 高位 * 65536) 並乘以 0.1
        flow_raw = data[self.OFFSET_FLOW_L] + data[self.OFFSET_FLOW_H] * 65536
        min_flow_raw = data[self.OFFSET_MIN_FLOW_L] + data[self.OFFSET_MIN_FLOW_H] * 65536

        return {
            'pipe_num': pipe_num,
            'flow': flow_raw * 0.1,
            'min_flow': min_flow_raw * 0.1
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
        """檢查清洗結束信號"""
        data = self.plc.read_words(self.COMPLETE_SIGNAL_ADDR, 1)
        if data:
            return data[0] == 1
        return False

    def check_washing_signal(self) -> bool:
        """檢查清洗中信號"""
        data = self.plc.read_words(self.WASHING_SIGNAL_ADDR, 1)
        if data:
            return data[0] == 1
        return False

    def clear_complete_signal(self) -> bool:
        """清除清洗結束信號 (寫入 0)"""
        return self.plc.write_word(self.COMPLETE_SIGNAL_ADDR, 0)

    def save_to_excel(self, pipe_data_list: list, start_time: datetime = None, end_time: datetime = None) -> str:
        """
        將數據寫入 Excel 並另存檔案

        Args:
            pipe_data_list: 管路數據列表
            start_time: 清洗開始時間
            end_time: 清洗結束時間

        Returns:
            儲存的檔案名稱
        """
        # 產生檔名: 日期+時間
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        new_filename = f"wash_test_{timestamp}.xlsx"
        new_filepath = self.results_path / new_filename

        # 複製樣板檔案
        shutil.copy(self.sample_file, new_filepath)

        # 開啟並寫入數據
        wb = load_workbook(new_filepath)
        ws = wb.worksheets[self.EXCEL_SHEET_INDEX]  # 使用第二個工作表

        start_time_str = start_time.strftime("%Y-%m-%d %H:%M:%S") if start_time else ""
        end_time_str = end_time.strftime("%Y-%m-%d %H:%M:%S") if end_time else ""

        # 寫入每個管路的數據到對應的列
        for pipe_data in pipe_data_list:
            pipe_num = pipe_data['pipe_num']
            row = self.EXCEL_DATA_START_ROW + pipe_num - 1  # 管路1=Row4, 管路2=Row5...

            # 判斷 OK/NG (流量 >= 最小流量 為 OK)
            is_ok = pipe_data['flow'] >= pipe_data['min_flow'] and pipe_data['flow'] > 0
            ok_text = "OK" if is_ok else ""
            ng_text = "" if is_ok else "NG"

            # 如果流量為 0，則不顯示 OK/NG
            if pipe_data['flow'] == 0 and pipe_data['min_flow'] == 0:
                ok_text = ""
                ng_text = ""

            # 寫入對應欄位
            ws.cell(row=row, column=self.EXCEL_COL_FLOW, value=pipe_data['flow'])
            ws.cell(row=row, column=self.EXCEL_COL_MIN_FLOW, value=pipe_data['min_flow'])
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
        print("管路清洗系統監控程式")
        print("=" * 60)
        print(f"監控 D{self.COMPLETE_SIGNAL_ADDR} 清洗結束信號")
        print(f"監控 D{self.WASHING_SIGNAL_ADDR} 清洗中信號")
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

                # 檢查清洗中信號 (D3081)
                washing = self.check_washing_signal()
                if washing and self.last_washing_signal == 0:
                    # 清洗中信號從 0 變成 1，記錄開始時間
                    self.wash_start_time = datetime.now()
                    print(f"\n[{self.wash_start_time}] 清洗開始! (D3081: 0->1)")
                elif not washing and self.last_washing_signal == 1:
                    # 清洗中信號從 1 變成 0
                    print(f"[{datetime.now()}] 清洗中信號結束 (D3081: 1->0)")
                self.last_washing_signal = 1 if washing else 0

                # 檢查清洗結束信號
                complete = self.check_complete_signal()

                if complete:
                    self.wash_end_time = datetime.now()
                    print(f"\n[{self.wash_end_time}] 清洗結束信號觸發!")

                    # 顯示清洗時間資訊
                    if self.wash_start_time:
                        duration = self.wash_end_time - self.wash_start_time
                        print(f"清洗開始時間: {self.wash_start_time.strftime('%Y-%m-%d %H:%M:%S')}")
                        print(f"清洗結束時間: {self.wash_end_time.strftime('%Y-%m-%d %H:%M:%S')}")
                        print(f"清洗耗時: {duration.total_seconds():.1f} 秒")

                    # 讀取所有管路數據
                    print("正在讀取管路數據...")
                    all_data = self.read_all_pipes()

                    if all_data:
                        # 顯示讀取到的數據
                        print("\n讀取到的數據:")
                        print("-" * 70)
                        for pipe in all_data:
                            # 判斷 OK/NG
                            if pipe['flow'] == 0 and pipe['min_flow'] == 0:
                                result = "---"
                            elif pipe['flow'] >= pipe['min_flow']:
                                result = "OK"
                            else:
                                result = "NG"
                            print(f"  管路 {pipe['pipe_num']}: "
                                  f"清洗流量={pipe['flow']:.1f} L/min, "
                                  f"最小流量={pipe['min_flow']:.1f} L/min, "
                                  f"結果={result}")
                        print("-" * 70)

                        # 儲存到 Excel
                        filename = self.save_to_excel(all_data, self.wash_start_time, self.wash_end_time)
                        print(f"數據已儲存至: {filename}")

                    # 重置時間
                    self.wash_start_time = None
                    self.wash_end_time = None

                    # 清除結束信號
                    if self.clear_complete_signal():
                        print("已清除清洗結束信號")
                    else:
                        print("警告: 無法清除清洗結束信號")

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

    monitor = WashMonitor(PLC_IP, PLC_PORT)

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
