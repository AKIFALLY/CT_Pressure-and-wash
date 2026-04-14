"""
三菱 PLC Ethernet 讀取程式
使用 MC Protocol Format 4 (Binary)
讀取 D3000 連續 100 個 Word
"""

import socket
import struct
import time
from datetime import datetime


class MitsubishiPLC:
    def __init__(self, ip: str, port: int = 5000):
        """
        初始化 PLC 連線參數

        Args:
            ip: PLC IP 位址
            port: 通訊埠 (預設 5000)
        """
        self.ip = ip
        self.port = port
        self.socket = None
        self.timeout = 3.0

    def connect(self) -> bool:
        """建立連線"""
        try:
            self.socket = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            self.socket.settimeout(self.timeout)
            self.socket.connect((self.ip, self.port))
            print(f"[{datetime.now()}] 已連線到 PLC: {self.ip}:{self.port}")
            return True
        except Exception as e:
            print(f"[{datetime.now()}] 連線失敗: {e}")
            return False

    def disconnect(self):
        """關閉連線"""
        if self.socket:
            self.socket.close()
            self.socket = None
            print(f"[{datetime.now()}] 已斷開連線")

    def _build_read_command(self, device_code: str, start_address: int, num_points: int) -> bytes:
        """
        建立 MC Protocol Format 4 (Binary) 讀取指令

        Args:
            device_code: 元件代碼 (如 'D')
            start_address: 起始位址
            num_points: 讀取點數

        Returns:
            完整的指令封包
        """
        # 子標頭 (Subheader) - Format 4 Binary
        subheader = struct.pack('<H', 0x5000)  # 讀取指令

        # 網路編號
        network_no = 0x00

        # PC 編號
        pc_no = 0xFF

        # 請求目的地模組 I/O 編號
        request_dest_io = 0x03FF

        # 請求目的地模組站號
        request_dest_station = 0x00

        # 請求資料長度 (從監視計時器開始計算)
        # 監視計時器(2) + 指令(2) + 子指令(2) + 起始元件(4) + 元件代碼(2) + 點數(2) = 14
        request_data_length = 12

        # 監視計時器 (單位: 250ms, 0x0010 = 4秒)
        monitoring_timer = 0x0010

        # 指令: 0401 = 批量讀取
        command = 0x0401

        # 子指令: 0000 = Word 單位
        subcommand = 0x0000

        # 起始元件位址 (3 bytes) + 元件代碼 (1 byte)
        # D 暫存器的元件代碼為 0xA8
        device_codes = {
            'D': 0xA8,
            'W': 0xB4,
            'R': 0xAF,
            'M': 0x90,
            'X': 0x9C,
            'Y': 0x9D,
        }

        device = device_codes.get(device_code.upper(), 0xA8)

        # 組合封包
        packet = struct.pack('<H', 0x5000)  # 子標頭
        packet += struct.pack('<B', network_no)  # 網路編號
        packet += struct.pack('<B', pc_no)  # PC 編號
        packet += struct.pack('<H', request_dest_io)  # 請求目的地模組 I/O
        packet += struct.pack('<B', request_dest_station)  # 請求目的地模組站號
        packet += struct.pack('<H', request_data_length)  # 請求資料長度
        packet += struct.pack('<H', monitoring_timer)  # 監視計時器
        packet += struct.pack('<H', command)  # 指令
        packet += struct.pack('<H', subcommand)  # 子指令
        packet += struct.pack('<I', start_address)[:3]  # 起始元件 (3 bytes)
        packet += struct.pack('<B', device)  # 元件代碼
        packet += struct.pack('<H', num_points)  # 點數

        return packet

    def read_words(self, device_code: str, start_address: int, num_points: int) -> list:
        """
        讀取 Word 資料

        Args:
            device_code: 元件代碼 (如 'D')
            start_address: 起始位址
            num_points: 讀取點數

        Returns:
            讀取到的資料列表，失敗時回傳空列表
        """
        if not self.socket:
            print(f"[{datetime.now()}] 錯誤: 尚未連線")
            return []

        try:
            # 建立並發送指令
            command = self._build_read_command(device_code, start_address, num_points)
            self.socket.send(command)

            # 接收回應
            # 回應標頭長度: 子標頭(2) + 網路編號(1) + PC編號(1) + I/O(2) + 站號(1) + 資料長度(2) + 結束代碼(2) = 11
            response = self.socket.recv(11 + num_points * 2)

            if len(response) < 11:
                print(f"[{datetime.now()}] 回應長度不足")
                return []

            # 解析結束代碼
            end_code = struct.unpack('<H', response[9:11])[0]

            if end_code != 0:
                print(f"[{datetime.now()}] PLC 回應錯誤碼: 0x{end_code:04X}")
                return []

            # 解析資料
            data = []
            for i in range(num_points):
                offset = 11 + i * 2
                if offset + 2 <= len(response):
                    value = struct.unpack('<H', response[offset:offset+2])[0]
                    data.append(value)

            return data

        except socket.timeout:
            print(f"[{datetime.now()}] 通訊逾時")
            return []
        except Exception as e:
            print(f"[{datetime.now()}] 讀取錯誤: {e}")
            return []


def main():
    # ===== 設定參數 =====
    PLC_IP = "192.168.1.1"  # 請修改為實際的 PLC IP
    PLC_PORT = 5000          # 請修改為實際的通訊埠
    START_ADDRESS = 3000     # D3000
    NUM_POINTS = 100         # 100 個 Word
    INTERVAL = 1.0           # 每秒讀取一次
    # ====================

    plc = MitsubishiPLC(PLC_IP, PLC_PORT)

    # 嘗試連線
    if not plc.connect():
        print("無法連線到 PLC，程式結束")
        return

    try:
        print(f"\n開始每 {INTERVAL} 秒讀取 D{START_ADDRESS} ~ D{START_ADDRESS + NUM_POINTS - 1}")
        print("按 Ctrl+C 停止\n")
        print("-" * 60)

        while True:
            # 讀取資料
            data = plc.read_words('D', START_ADDRESS, NUM_POINTS)

            if data:
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                print(f"\n[{timestamp}] 讀取成功，共 {len(data)} 個 Word:")

                # 每行顯示 10 個數值
                for i in range(0, len(data), 10):
                    row_data = data[i:i+10]
                    addr_start = START_ADDRESS + i
                    values_str = " ".join(f"{v:5d}" for v in row_data)
                    print(f"  D{addr_start:04d}-D{addr_start+len(row_data)-1:04d}: {values_str}")
            else:
                print(f"[{datetime.now()}] 讀取失敗")

            # 等待下一次讀取
            time.sleep(INTERVAL)

    except KeyboardInterrupt:
        print("\n\n使用者中斷程式")
    finally:
        plc.disconnect()


if __name__ == "__main__":
    main()
