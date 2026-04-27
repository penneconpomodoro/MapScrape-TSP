# NOTE
# Chromeのバージョンに合わせてchromedriverのアップデートが必要
# pip install chromedriver-binary==version

import os
import time
import datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
import tkinter as tk
from tkinter import filedialog

class OptimizeRoute:
    def __init__(self):
        # Selenium設定
        self.options = Options()
        self.options.add_experimental_option('detach', True)
        self.driver = webdriver.Chrome(options=self.options)
        self.driver.implicitly_wait(10)
        
        # 設定初期値
        self.depth = 5
        self.limitation = 100000
        self.locations = []
        self.time_matrix = None
        self.is_round_trip = False
        
        # キャッシュ管理
        self.cache_file = 'driving_time_cache.xlsx'
        self.working_memory = ""
        self.time_cache = {}
        self.load_cache()

    def load_cache(self):
        """Excelから走行時間データを読み込み辞書化"""
        if os.path.exists(self.cache_file):
            try:
                df = pd.read_excel(self.cache_file)
                # A:出発地, B:到着地, C:所要時間
                for _, row in df.iterrows():
                    self.time_cache[(row['出発地'], row['到着地'])] = row['所要時間']
                print(f"Loaded {len(self.time_cache)} records from cache.")
            except Exception as e:
                print(f"Cache load error: {e}")

    def save_cache(self):
        """現在の辞書をExcelに保存"""
        data = [{'出発地': k[0], '到着地': k[1], '所要時間': v} for k, v in self.time_cache.items()]
        pd.DataFrame(data).to_excel(self.cache_file, index=False)
        print(f"Cache saved to {self.cache_file}")

    def get_hour_from_maps(self, src, dst, wait=3):
        """Googleマップから実測時間を取得"""
        self.driver.get(f"https://www.google.co.jp/maps/dir/{src}/{dst}")
        
        # 2026/4/16 時点のXPATH
        car_xpath = "/html/body/div[1]/div[2]/div[9]/div[3]/div[1]/div[2]/div/div[2]/div/div/div/div[2]/button/div[1]"
#        time_xpath = "/html/body/div[1]/div[2]/div[9]/div[8]/div/div/div[1]/div[2]/div/div[1]/div/div/div[5]/div[1]/div[1]/div/div[1]/div[1]"
        # 2026/4/26 時点のXPATH
        time_xpath = "/html/body/div[1]/div[2]/div[9]/div[9]/div/div/div[1]/div[2]/div/div[1]/div/div/div[5]/div[1]/div[1]/div/div[1]/div[1]"
        km_xpath = "/html/body/div[1]/div[2]/div[9]/div[9]/div/div/div[1]/div[2]/div/div[1]/div/div/div[5]/div[1]/div[1]/div/div[1]/div[2]/div"

        try:
            self.driver.find_element(By.XPATH, car_xpath).click()
            time.sleep(wait)
            s = self.driver.find_element(By.XPATH, time_xpath).text
            
            hour, minute = 0, 0
            if '時間' in s:
                ss = s.partition('時間')
                hour = int(ss[0])
                if '分' in ss[2]:
                    minute = int(ss[2].partition('分')[0])
            elif '分' in s:
                minute = int(s.partition('分')[0])
            return hour * 60 + minute
        except Exception:
            return 9999 # 取得失敗時

    def get_hours_efficiently(self, mode="scraping"):
        """キャッシュを活用して行列を作成"""
        LEN = len(self.locations)
        self.time_matrix = [[0 for _ in range(LEN)] for _ in range(LEN)]
        
        total_ij = LEN * (LEN - 1)
        need_scraping = sum(
            1 for i in range(LEN)
            for j in set(range(LEN)) - {i}
            if (self.locations[i], self.locations[j]) not in self.time_cache
            or self.time_cache[(self.locations[i], self.locations[j])] == 9999
        )
        print(f"Need scraping ... {need_scraping} out of {total_ij}")

        current_ij = 0
        current_scraped = 0
        start_scraping = time.time()
        for i in range(LEN):
            for j in set(range(LEN)) - {i}:
                src, dst = self.locations[i], self.locations[j]
                current_ij += 1
                
                if (src, dst) in self.time_cache and self.time_cache[(src, dst)] < 9999:
                    self.time_matrix[i][j] = self.time_cache[(src, dst)]
                else:
                    if mode == "scraping":
                        val = self.get_hour_from_maps(src, dst)
                    else:
                        val = 9999
                    self.time_cache[(src, dst)] = val
                    self.time_matrix[i][j] = val
                    if mode == "scraping": self.save_cache()
                    current_scraped += 1
                    time_scraping = time.time() - start_scraping
                    print(f"({current_scraped}/{need_scraping}/{current_ij}/{total_ij}/{time_scraping:.2f} s) Scraping: {src} -> {dst} = {val} min")

    def load_input_excel(self, file_path):
        """指示書Excelから地点と周回フラグを読み込む"""
        df = pd.read_excel(file_path, header=None)
        self.locations = df.iloc[1:, 0].dropna().tolist()
        # B2セルのON/OFFを確認
        flag_val = str(df.iloc[1, 1]).upper()
        self.is_round_trip = (flag_val == "ON")
        print(f"Loaded {len(self.locations)} locations. Round Trip: {self.is_round_trip}")

        base, ext = os.path.splitext(file_path)
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        self.working_memory = f"{base}_working_memory_{timestamp}{ext}"

    def quick_solution(self):
        """経路探索ロジック"""
        N = len(self.time_matrix)
        graph = {i: {j: self.time_matrix[i][j] for j in range(N) if i != j} for i in range(N)}
        
        oldFill = [[[0], 0]] # [経路リスト, 合計時間]
        while True:
            fill = []
            for path, current_time in oldFill:
                now = path[-1]
                # まだ訪問していない地点を抽出
                candidates = [j for j in graph[now].keys() if j not in path]
                
                if not candidates: continue
                
                # ゴール固定（最後はN-1を目指す）の場合の制御
                if len(candidates) >= 2:
                    candidates = [j for j in candidates if j != N-1]
                
                # ビームサーチ的な絞り込み
                if self.depth and len(path) > self.depth:
                    candidates = sorted(candidates, key=lambda x: graph[now][x])[:self.depth]
                
                for next_node in candidates:
                    fill.append([path + [next_node], current_time + graph[now][next_node]])
            
            if not fill: break
            oldFill = fill
            if self.limitation and len(oldFill) > self.limitation:
                oldFill = sorted(oldFill, key=lambda x: x[1])[:self.limitation]

        # 周回設定時の処理
        if self.is_round_trip:
            for res in oldFill:
                start, last = res[0][0], res[0][-1]
                res[1] += self.time_matrix[last][start]
                res[0].append(start)

        # 最短ルートのみ抽出
        min_t = min(r[1] for r in oldFill)
        return [r for r in oldFill if r[1] == min_t]

    def quick_solution_v2(self):
        # 事前に中央値ベクトルを計算しておく
        # 各地点から他地点への移動時間の中央値をリスト化
        medians = [pd.Series(row).replace(0, pd.NA).median() for row in self.time_matrix]
        
        N = len(self.time_matrix)
        # [経路, 現在のコスト, 推定残りコストの合計]
        oldFill = [[[0], 0]] 
        
        for step in range(N - 1):
            fill = []
            for path, cost in oldFill:
                last = path[-1]
                unvisited = [j for j in range(N) if j not in path]
                
                for next_node in unvisited:
                    new_cost = cost + self.time_matrix[last][next_node]
                    # 未訪問地点の「中央値」を足して、将来の期待値を計算
                    estimated_future = sum(medians[k] for k in unvisited if k != next_node)
                    total_expected = new_cost + estimated_future
                    
                    fill.append([path + [next_node], new_cost, total_expected])
            
            # --- 枝刈りロジック ---
            # 1. 期待値(total_expected)でソート
            fill.sort(key=lambda x: x[2])
            
            # 2. N^2 (または一定数) を超えたら、多様性を維持しつつカット
            if len(fill) > self.limitation:
                # 終点ごとにベストなものだけを残す等の処理を入れると、N^2に抑えつつ精度が出る
                fill = fill[:self.limitation]
                
            oldFill = [[f[0], f[1]] for f in fill]

        # 周回設定時の処理
        if self.is_round_trip:
            for res in oldFill:
                start, last = res[0][0], res[0][-1]
                res[1] += self.time_matrix[last][start]
                res[0].append(start)

        # 最短ルートのみ抽出
        min_t = min(r[1] for r in oldFill)
        return [r for r in oldFill if r[1] == min_t]

    def insertion_solution(self):
        N = len(self.locations)

        # 初期ルート: 周回なら [0, 1, 0]、片道なら [0, 1]
        # ※1は便宜上の次の地点
        initial_route = [0, 1]
        initial_cost = self.time_matrix[0][1]
        if self.is_round_trip:
            initial_route += [0]
            initial_cost += self.time_matrix[1][0]
        current_routes = [[initial_route, initial_cost]] 
        unvisited = set(range(2, N))
        
        start_ts = time.time()
        for k in unvisited:
            new_candidates = []
            for j in current_routes:
                path = j[0]
                cost = j[1]
                # pathの全隙間に地点kを挿入してみる
                for i in range(len(path) - 1):
                    A, B = path[i], path[i+1]
                    added_cost = self.time_matrix[A][k] + self.time_matrix[k][B] - self.time_matrix[A][B]
                    new_path = path[:i+1] + [k] + path[i+1:]
                    new_candidates.append([new_path, cost + added_cost])
            
            # --- 枝刈り ---
            # 期待値でソートして N^2 程度に絞る
            new_candidates.sort(key=lambda x: x[1])
#            current_routes = new_candidates[:N**2]
#            current_routes = new_candidates[:k**2]
#            current_routes = new_candidates[:5040] # 7!
            current_routes = new_candidates[:min(k**2, 2500)]
            current_routes =  [r for r in new_candidates if r[1] <= current_routes[-1][1]]
            self.swap_to_disk(current_routes, k)
            time_elapsed = time.time() - start_ts
            print(f"Step {k} ... Done {time_elapsed:.2f} s")

        # 最短ルートのみ抽出
        min_t = min(r[1] for r in current_routes)
        return [r for r in current_routes if r[1] == min_t]

    def get_write_mode(sele, output_path):
        # 書き込みモードの設定
        # ファイルが存在する場合は 'a' (append)、存在しない場合は 'w' (write)
        return 'a' if os.path.exists(output_path) else 'w'

    def export_results(self, min_routes, output_path, time_elapsed):
        """計算結果を書き出し（同名シートがあれば置換）"""
        
        # if_sheet_exists='replace' を使うことで、同名シートを削除して作り直す
        # ※ mode='a' の時のみ有効なオプション
        mode = self.get_write_mode(output_path)
        writer_args = {'engine': 'openpyxl', 'mode': mode}
        if mode == 'a':
            writer_args['if_sheet_exists'] = 'replace'

        with pd.ExcelWriter(output_path, **writer_args) as writer:
            for idx, (indices, t) in enumerate(min_routes):
                names = [self.locations[i] for i in indices]
                lap_times = [0] + [self.time_cache[(names[i-1], names[i])] for i in range(1, len(names))]
                cumsum_times = [sum(lap_times[:i+1]) for i in range(len(lap_times))]
                df = pd.DataFrame({'順序': range(1, len(names)+1), '地点名': names, '区間分': lap_times, '累計分': cumsum_times})
                
                summary = pd.DataFrame([
                    {'順序': '合計'   , '地点名': f"{t} 分"},
                    {'順序': 'URL'   , '地点名': f"https://www.google.co.jp/maps/dir/{'/'.join(names)}"},
                    {'順序': '探索時間', '地点名': f"{time_elapsed:.2f} s"}
                ])
                sheet_name = f'Route_{idx+1}'
                pd.concat([df, summary]).to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"Results saved to {output_path}")

    # 探索中のデータをExcelに逃がすイメージ
    def swap_to_disk(self, data_list, step):
        df = pd.DataFrame(data_list)
        # テンポラリファイルに書き出し
        mode = self.get_write_mode(self.working_memory)
        writer_args = {'engine': 'openpyxl', 'mode': mode}
        if mode == 'a':
            writer_args['if_sheet_exists'] = 'replace'
        with pd.ExcelWriter(self.working_memory, **writer_args) as writer:
            df.to_excel(writer, sheet_name=f'Step_{step}', index=False)
    
    def load_from_disk(self, step):
        # 必要なステップのデータだけロード
        return pd.read_excel(self.working_memory, sheet_name=f'Step_{step}').values.tolist()

    def estimate_remaining_medians(self, unvisited_indices):
        """未訪問地点の『挿入コスト期待値』の合計を返す"""
        if not unvisited_indices:
            return 0
        # 事前に計算しておいたmedians（各地点から他地点への移動時間の中央値）を利用
        return sum(self.medians[k] for k in unvisited_indices)

def select_input_file():
    """ファイル選択ダイアログを表示し、パスを返す"""
    root = tk.Tk()
    root.withdraw() # メインウィンドウを非表示にする
    # ファイル選択ダイアログを表示
    file_path = filedialog.askopenfilename(
        title="指示書Excelを選択してください",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    root.destroy() # 使い終わったら破棄
    return file_path

# --- 実行メイン ---
if __name__ == "__main__":
    # ダイアログでファイルを選択
    input_file = select_input_file()
    
    if not input_file:
        print("ファイルが選択されませんでした。終了します。")
        exit()

    base, ext = os.path.splitext(input_file)
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    output_file = f"{base}_最適化結果_{timestamp}{ext}"

    optimizer = OptimizeRoute()

    # 1. 入力読み込み
    optimizer.load_input_excel(input_file)
    
    # 2. 時間行列作成（キャッシュ＆スクレイピング）
    print('Starting time matrix creation...')
    start_scraping = time.time()
    mode = "strict"
    mode = "scraping"
    optimizer.get_hours_efficiently(mode)
    time_scraping = time.time() - start_scraping
    
    # 3. 探索実行
    print('Searching best routes...')
    start_ts = time.time()
#    results = optimizer.quick_solution()
#    results = optimizer.quick_solution_v2()
    results = optimizer.insertion_solution()
    time_elapsed = time.time() - start_ts
    
    # 4. 結果書き出し
    optimizer.export_results(results, output_file, time_elapsed)
    
    print(f'Finished! Elapsed: {time_elapsed:.2f}s')
    optimizer.driver.quit()