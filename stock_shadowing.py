"""
주식 쉐도잉 공부법 프로그램
영상 내용: "독학으로 가장 빠르게 주식 초보 탈출하려면 이것만 죽어라 할겁니다"
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
from datetime import datetime, timedelta
import time
import re
import json
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
import os
from pykrx import stock


class StockShadowingAnalyzer:
    """주식 쉐도잉 분석 클래스"""
    
    def __init__(self, target_date=None):
        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        }
        self.base_url = "https://finance.naver.com"
        if target_date:
            # YYYYMMDD 형식으로 받은 경우
            if len(target_date) == 8 and target_date.isdigit():
                self.target_date = target_date
                self.today = f"{target_date[:4]}-{target_date[4:6]}-{target_date[6:8]}"
            else:
                # YYYY-MM-DD 형식으로 받은 경우
                self.today = target_date
                self.target_date = target_date.replace('-', '')
        else:
            self.today = datetime.now().strftime('%Y-%m-%d')
            self.target_date = datetime.now().strftime('%Y%m%d')
        
    def get_surge_stocks(self, min_rate=15.0):
        """
        15% 이상 급등한 종목 수집
        
        Args:
            min_rate: 최소 등락률 (%)
        
        Returns:
            DataFrame: 급등 종목 정보
        """
        print(f"\n[1단계] {min_rate}% 이상 급등 종목 수집 중...")
        
        try:
            # 네이버 증권 시세 페이지에서 급등주 가져오기
            url = f"{self.base_url}/sise/sise_rise.naver"
            response = requests.get(url, headers=self.headers, timeout=10)
            response.raise_for_status()
            soup = BeautifulSoup(response.text, 'html.parser')
            
            stocks = []
            # 급등주 테이블 찾기
            table = soup.select_one('table.type_2')
            if not table:
                # 대체 선택자 시도
                table = soup.select_one('.box_type_l table')
            
            if table:
                rows = table.select('tr')[1:]  # 헤더 제외
                for row in rows:
                    cells = row.select('td')
                    if len(cells) < 10:
                        continue
                    
                    try:
                        # 종목명과 코드
                        name_cell = cells[1].select_one('a')
                        if not name_cell:
                            continue
                        
                        stock_name = name_cell.text.strip()
                        href = name_cell.get('href', '')
                        stock_code = re.search(r'code=(\d+)', href)
                        stock_code = stock_code.group(1) if stock_code else ''
                        
                        # 현재가
                        current_price = self._parse_number(cells[2].text.strip())
                        
                        # 전일대비
                        change_price = self._parse_number(cells[3].text.strip())
                        
                        # 등락률
                        change_rate_text = cells[4].text.strip()
                        change_rate = float(re.sub(r'[^\d.]', '', change_rate_text))
                        
                        # 거래량
                        volume = self._parse_number(cells[5].text.strip())
                        
                        # 거래대금
                        value = self._parse_number(cells[6].text.strip())
                        
                        # 고가/저가 (변동폭 계산용)
                        high = self._parse_number(cells[7].text.strip())
                        low = self._parse_number(cells[8].text.strip())
                        
                        # 변동폭 계산
                        if current_price > 0:
                            volatility = ((high - low) / current_price) * 100
                        else:
                            volatility = 0
                        
                        if change_rate >= min_rate:
                            stocks.append({
                                '종목코드': stock_code,
                                '종목명': stock_name,
                                '현재가': current_price,
                                '전일대비': change_price,
                                '등락률(%)': change_rate,
                                '거래량': volume,
                                '거래대금': value,
                                '고가': high,
                                '저가': low,
                                '변동폭(%)': volatility,
                                '수집일': self.today
                            })
                    except Exception as e:
                        continue
                
                print(f"  ✓ {len(stocks)}개 급등 종목 발견")
                return pd.DataFrame(stocks)
            else:
                print("  ✗ 급등주 테이블을 찾을 수 없습니다.")
                return pd.DataFrame()
                
        except Exception as e:
            print(f"  ✗ 급등주 수집 오류: {e}")
            return pd.DataFrame()
    
    def get_high_volume_stocks(self, min_value=50000000000, min_volatility=6.0):
        """
        거래대금 500억 이상이면서 변동폭 6% 이상인 종목 수집
        
        Args:
            min_value: 최소 거래대금 (원)
            min_volatility: 최소 변동폭 (%)
        
        Returns:
            DataFrame: 거래대금 상위 종목 정보
        """
        print(f"\n[2단계] 거래대금 {min_value/100000000:.0f}억 이상, 변동폭 {min_volatility}% 이상 종목 수집 중...")
        
        try:
            # 네이버 증권 거래대금 상위 페이지
            url = f"{self.base_url}/sise/sise_market_sum.naver?sosok=0&page=1"
            response = requests.get(url, headers=self.headers, timeout=10)
            response.raise_for_status()
            soup = BeautifulSoup(response.text, 'html.parser')
            
            stocks = []
            table = soup.select_one('table.type_2')
            if not table:
                table = soup.select_one('.box_type_l table')
            
            if table:
                rows = table.select('tr')[1:]  # 헤더 제외
                for row in rows:
                    cells = row.select('td')
                    if len(cells) < 10:
                        continue
                    
                    try:
                        # 종목명과 코드
                        name_cell = cells[1].select_one('a')
                        if not name_cell:
                            continue
                        
                        stock_name = name_cell.text.strip()
                        href = name_cell.get('href', '')
                        stock_code = re.search(r'code=(\d+)', href)
                        stock_code = stock_code.group(1) if stock_code else ''
                        
                        # 현재가
                        current_price = self._parse_number(cells[2].text.strip())
                        
                        # 전일대비
                        change_price = self._parse_number(cells[3].text.strip())
                        
                        # 등락률
                        change_rate_text = cells[4].text.strip()
                        change_rate = float(re.sub(r'[^\d.]', '', change_rate_text))
                        
                        # 거래량
                        volume = self._parse_number(cells[5].text.strip())
                        
                        # 거래대금
                        value = self._parse_number(cells[6].text.strip())
                        
                        # 고가/저가
                        high = self._parse_number(cells[7].text.strip())
                        low = self._parse_number(cells[8].text.strip())
                        
                        # 변동폭 계산
                        if current_price > 0:
                            volatility = ((high - low) / current_price) * 100
                        else:
                            volatility = 0
                        
                        # 조건: 거래대금 500억 이상, 변동폭 6% 이상, 상승
                        if value >= min_value and volatility >= min_volatility and change_rate > 0:
                            stocks.append({
                                '종목코드': stock_code,
                                '종목명': stock_name,
                                '현재가': current_price,
                                '전일대비': change_price,
                                '등락률(%)': change_rate,
                                '거래량': volume,
                                '거래대금': value,
                                '고가': high,
                                '저가': low,
                                '변동폭(%)': volatility,
                                '수집일': self.today
                            })
                    except Exception as e:
                        continue
                
                print(f"  ✓ {len(stocks)}개 거래대금 상위 종목 발견")
                return pd.DataFrame(stocks)
            else:
                print("  ✗ 거래대금 테이블을 찾을 수 없습니다.")
                return pd.DataFrame()
                
        except Exception as e:
            print(f"  ✗ 거래대금 상위 종목 수집 오류: {e}")
            return pd.DataFrame()
    
    def analyze_keyword(self, stock_name, stock_code):
        """
        종목의 급등 이유/키워드 분석 (뉴스 검색)
        
        Args:
            stock_name: 종목명
            stock_code: 종목코드
        
        Returns:
            str: 키워드 (예: "HBM3", "신약개발" 등)
        """
        try:
            # 네이버 뉴스 검색
            search_query = f"{stock_name} 급등 이유"
            url = f"https://search.naver.com/search.naver?where=news&query={search_query}"
            
            response = requests.get(url, headers=self.headers, timeout=5)
            response.raise_for_status()
            soup = BeautifulSoup(response.text, 'html.parser')
            
            # 뉴스 제목에서 키워드 추출
            news_titles = []
            news_items = soup.select('.news_tit, .api_subject_bx a')
            for item in news_items[:5]:  # 상위 5개만
                title = item.text.strip()
                if title:
                    news_titles.append(title)
            
            # 키워드 추출 (간단한 패턴 매칭)
            keywords = []
            keyword_patterns = [
                r'HBM\d+', r'반도체', r'메모리', r'AI', r'인공지능',
                r'신약', r'바이오', r'제약', r'치료제', r'개발',
                r'2차전지', r'배터리', r'전기차', r'EV',
                r'가상현실', r'VR', r'AR', r'메타버스',
                r'로봇', r'자동화', r'스마트팩토리',
                r'태양광', r'풍력', r'재생에너지',
                r'클라우드', r'데이터센터', r'서버',
                r'5G', r'6G', r'통신',
                r'소비재', r'유통', r'이커머스'
            ]
            
            all_text = ' '.join(news_titles)
            for pattern in keyword_patterns:
                matches = re.findall(pattern, all_text, re.IGNORECASE)
                keywords.extend(matches)
            
            # 중복 제거 및 정리
            keywords = list(set(keywords))
            
            if keywords:
                return ', '.join(keywords[:3])  # 상위 3개만
            else:
                # 종목명 기반으로 기본 키워드 생성
                return f"{stock_name} 관련"
                
        except Exception as e:
            return f"{stock_name} 관련"
    
    def analyze_all_stocks(self, df):
        """
        모든 종목에 대해 키워드 분석 수행
        
        Args:
            df: 종목 데이터프레임
        
        Returns:
            DataFrame: 키워드가 추가된 데이터프레임
        """
        if df.empty:
            return df
        
        print(f"\n[3단계] {len(df)}개 종목의 키워드 분석 중...")
        
        keywords_list = []
        for idx, row in df.iterrows():
            stock_name = row['종목명']
            stock_code = row['종목코드']
            
            print(f"  분석 중: {stock_name} ({idx+1}/{len(df)})")
            keyword = self.analyze_keyword(stock_name, stock_code)
            keywords_list.append(keyword)
            
            time.sleep(0.5)  # 서버 부하 방지
        
        df['키워드'] = keywords_list
        print(f"  ✓ 키워드 분석 완료")
        
        return df
    
    def create_keyword_calendar(self, df, output_file='keyword_calendar.xlsx'):
        """
        일간 키워드 캘린더 생성
        
        Args:
            df: 종목 데이터프레임
            output_file: 출력 파일명
        """
        if df.empty:
            print("  ✗ 데이터가 없어 캘린더를 생성할 수 없습니다.")
            return
        
        print(f"\n[4단계] 일간 키워드 캘린더 생성 중...")
        
        # 키워드별로 그룹화
        keyword_groups = {}
        for _, row in df.iterrows():
            keywords = str(row['키워드']).split(', ')
            for keyword in keywords:
                keyword = keyword.strip()
                if keyword:
                    if keyword not in keyword_groups:
                        keyword_groups[keyword] = []
                    keyword_groups[keyword].append({
                        '종목명': row['종목명'],
                        '종목코드': row['종목코드'],
                        '등락률(%)': row['등락률(%)'],
                        '거래대금': row['거래대금']
                    })
        
        # 주도 키워드 찾기 (3개 이상 종목)
        dominant_keywords = {k: v for k, v in keyword_groups.items() if len(v) >= 3}
        individual_keywords = {k: v for k, v in keyword_groups.items() if len(v) < 3}
        
        print(f"  ✓ 주도 키워드: {len(dominant_keywords)}개")
        print(f"  ✓ 개별 키워드: {len(individual_keywords)}개")
        
        # 엑셀 파일 생성
        wb = Workbook()
        ws = wb.active
        ws.title = f"일간_캘린더_{self.today}"
        
        # 헤더
        headers = ['키워드', '종목명', '종목코드', '등락률(%)', '거래대금(억)', '평균상승률(%)', '총거래대금(억)']
        ws.append(headers)
        
        # 스타일 적용
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF')
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # 주도 키워드 먼저 기록 (거래대금 순으로 정렬)
        sorted_dominant = sorted(dominant_keywords.items(), 
                                key=lambda x: sum(item['거래대금'] for item in x[1]), 
                                reverse=True)
        
        for keyword, stocks in sorted_dominant:
            total_value = sum(item['거래대금'] for item in stocks)
            avg_rate = sum(item['등락률(%)'] for item in stocks) / len(stocks)
            
            for i, stock in enumerate(stocks):
                if i == 0:
                    # 첫 번째 행에 키워드와 통계
                    ws.append([
                        keyword,
                        stock['종목명'],
                        stock['종목코드'],
                        stock['등락률(%)'],
                        stock['거래대금'] / 100000000,
                        avg_rate,
                        total_value / 100000000
                    ])
                else:
                    # 나머지 행은 키워드 없이
                    ws.append([
                        '',
                        stock['종목명'],
                        stock['종목코드'],
                        stock['등락률(%)'],
                        stock['거래대금'] / 100000000,
                        '',
                        ''
                    ])
            
            # 빈 행 추가
            ws.append([])
        
        # 개별 키워드 기록
        for keyword, stocks in individual_keywords.items():
            for stock in stocks:
                ws.append([
                    keyword,
                    stock['종목명'],
                    stock['종목코드'],
                    stock['등락률(%)'],
                    stock['거래대금'] / 100000000,
                    '',
                    ''
                ])
        
        # 열 너비 조정
        column_widths = [20, 20, 12, 12, 15, 15, 15]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        
        # 등락률 열에 조건부 서식
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=4):
            for cell in row:
                if cell.value and isinstance(cell.value, (int, float)):
                    if cell.value > 0:
                        cell.fill = PatternFill(start_color='FFE6E6', end_color='FFE6E6', fill_type='solid')
                    elif cell.value < 0:
                        cell.fill = PatternFill(start_color='E6F3FF', end_color='E6F3FF', fill_type='solid')
        
        wb.save(output_file)
        print(f"  ✓ 일간 키워드 캘린더 저장: {output_file}")
        
        return dominant_keywords, individual_keywords
    
    def create_monthly_calendar(self, daily_files=None, output_file='monthly_keyword_calendar.xlsx'):
        """
        월간 키워드 캘린더 생성 (일간 캘린더들을 통합)
        
        Args:
            daily_files: 일간 캘린더 파일 리스트 (없으면 현재 월의 파일들 자동 검색)
            output_file: 출력 파일명
        """
        print(f"\n[5단계] 월간 키워드 캘린더 생성 중...")
        
        # 일간 캘린더 파일 찾기
        if daily_files is None:
            current_month = datetime.now().strftime('%Y-%m')
            daily_files = [f for f in os.listdir('.') if f.startswith('keyword_calendar_') and current_month in f]
        
        if not daily_files:
            print("  ⚠ 일간 캘린더 파일이 없습니다. 일간 캘린더를 먼저 생성하세요.")
            return
        
        # 월간 데이터 수집
        monthly_data = {}
        
        for file in daily_files:
            try:
                df = pd.read_excel(file, sheet_name=0)
                date = file.replace('keyword_calendar_', '').replace('.xlsx', '')
                
                # 키워드별로 데이터 수집
                current_keyword = None
                for _, row in df.iterrows():
                    keyword = str(row['키워드']) if pd.notna(row['키워드']) else ''
                    if keyword and keyword != '':
                        current_keyword = keyword
                        if current_keyword not in monthly_data:
                            monthly_data[current_keyword] = {
                                '날짜': [],
                                '평균상승률': [],
                                '총거래대금': []
                            }
                    elif current_keyword and pd.notna(row.get('평균상승률(%)')):
                        # 통계 데이터 수집
                        if pd.notna(row.get('평균상승률(%)')):
                            monthly_data[current_keyword]['날짜'].append(date)
                            monthly_data[current_keyword]['평균상승률'].append(row.get('평균상승률(%)', 0))
                            monthly_data[current_keyword]['총거래대금'].append(row.get('총거래대금(억)', 0))
            except Exception as e:
                print(f"  ⚠ {file} 읽기 오류: {e}")
                continue
        
        if not monthly_data:
            print("  ✗ 월간 데이터를 수집할 수 없습니다.")
            return
        
        # 엑셀 파일 생성
        wb = Workbook()
        ws = wb.active
        ws.title = f"월간_캘린더_{datetime.now().strftime('%Y-%m')}"
        
        # 헤더
        headers = ['키워드', '날짜', '평균상승률(%)', '총거래대금(억)', '누적일수']
        ws.append(headers)
        
        # 스타일 적용
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF')
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # 키워드별로 정렬 (총거래대금 순)
        sorted_keywords = sorted(monthly_data.items(), 
                                key=lambda x: sum(x[1]['총거래대금']), 
                                reverse=True)
        
        for keyword, data in sorted_keywords:
            dates = data['날짜']
            avg_rates = data['평균상승률']
            total_values = data['총거래대금']
            
            # 키워드별 첫 행에 통계
            ws.append([
                keyword,
                ', '.join(dates),
                sum(avg_rates) / len(avg_rates) if avg_rates else 0,
                sum(total_values),
                len(dates)
            ])
            
            # 빈 행 추가
            ws.append([])
        
        # 열 너비 조정
        column_widths = [25, 40, 15, 18, 12]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        
        wb.save(output_file)
        print(f"  ✓ 월간 키워드 캘린더 저장: {output_file}")
    
    def create_keyword_encyclopedia(self, df, output_file='keyword_encyclopedia.xlsx'):
        """
        키워드 백과사전 생성 (차트 URL 포함)
        
        Args:
            df: 종목 데이터프레임
            output_file: 출력 파일명
        """
        if df.empty:
            print("  ✗ 데이터가 없어 백과사전을 생성할 수 없습니다.")
            return
        
        print(f"\n[6단계] 키워드 백과사전 생성 중...")
        
        # 엑셀 파일 생성
        wb = Workbook()
        ws = wb.active
        ws.title = "키워드_백과사전"
        
        # 헤더
        headers = ['키워드', '종목명', '종목코드', '3개월차트', '1년차트', '3년차트', '등락률(%)', '거래대금(억)']
        ws.append(headers)
        
        # 스타일 적용
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF')
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # 키워드별로 정리
        keyword_stocks = {}
        for _, row in df.iterrows():
            keywords = str(row['키워드']).split(', ')
            for keyword in keywords:
                keyword = keyword.strip()
                if keyword:
                    if keyword not in keyword_stocks:
                        keyword_stocks[keyword] = []
                    keyword_stocks[keyword].append(row)
        
        # 키워드 순으로 정렬하여 기록
        for keyword in sorted(keyword_stocks.keys()):
            for row in keyword_stocks[keyword]:
                stock_code = row['종목코드']
                stock_name = row['종목명']
                
                # 네이버 증권 차트 URL 생성
                chart_3m_url = f"=IMAGE(\"https://ssl.pstatic.net/imgfinance/chart/item/area/day/{stock_code}.png?period=3m\")"
                chart_1y_url = f"=IMAGE(\"https://ssl.pstatic.net/imgfinance/chart/item/area/day/{stock_code}.png?period=1y\")"
                chart_3y_url = f"=IMAGE(\"https://ssl.pstatic.net/imgfinance/chart/item/area/day/{stock_code}.png?period=3y\")"
                
                ws.append([
                    keyword,
                    stock_name,
                    stock_code,
                    chart_3m_url,
                    chart_1y_url,
                    chart_3y_url,
                    row['등락률(%)'],
                    row['거래대금'] / 100000000
                ])
            
            # 키워드 사이 빈 행
            ws.append([])
        
        # 열 너비 조정
        column_widths = [20, 20, 12, 30, 30, 30, 12, 15]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        
        # 차트 열 높이 조정
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            ws.row_dimensions[row[0].row].height = 150
        
        # 필터 추가
        ws.auto_filter.ref = f"A1:H{ws.max_row}"
        
        wb.save(output_file)
        print(f"  ✓ 키워드 백과사전 저장: {output_file}")
        print(f"  ⚠ 차트 이미지는 구글 스프레드시트에서 =IMAGE() 함수를 사용하세요.")
    
    def save_shadowing_data(self, df, output_file='shadowing_data.xlsx'):
        """
        쉐도잉 데이터를 이미지 양식에 맞게 저장 (KRX 데이터 사용)
        
        Args:
            df: 종목 데이터프레임 (KRX 데이터 또는 기존 데이터)
            output_file: 출력 파일명
        """
        if df.empty:
            print("  ✗ 데이터가 없어 저장할 수 없습니다.")
            return
        
        print(f"\n[5단계] 쉐도잉 데이터 저장 중...")
        
        # 엑셀 파일 생성
        wb = Workbook()
        ws = wb.active
        ws.title = f"급등주_쉐도잉_{self.today}"
        
        # 헤더 (이미지 양식에 맞게)
        headers = ['번호', '종목명', '종가', '등락률', '거래대금(억)', '상승 이유', '키워드']
        ws.append(headers)
        
        # 헤더 스타일 적용
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF', size=11)
        header_alignment = Alignment(horizontal='center', vertical='center')
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
        
        # 데이터 정렬 (등락률 높은 순)
        df_sorted = df.sort_values('등락률(%)', ascending=False)
        
        # 데이터 행 추가
        for idx, (_, row) in enumerate(df_sorted.iterrows(), start=1):
            # 번호
            number = idx
            
            # 종목명
            stock_name = str(row.get('종목명', ''))
            
            # 종가 (KRX 데이터는 '종가' 컬럼 사용, 기존 데이터는 '현재가' 사용)
            if '종가' in row:
                closing_price = int(row['종가'])
            elif '현재가' in row:
                closing_price = int(row['현재가'])
            else:
                closing_price = 0
            
            # 등락률 (소수점 둘째자리까지, + 기호 포함)
            change_rate = row['등락률(%)']
            change_rate_str = f"+{change_rate:.2f}%" if change_rate >= 0 else f"{change_rate:.2f}%"
            
            # 거래대금(억) - KRX 데이터는 이미 '거래대금(억)' 컬럼이 있을 수 있음
            if '거래대금(억)' in row:
                trading_value_int = int(row['거래대금(억)']) if row['거래대금(억)'] >= 1 else round(row['거래대금(억)'], 1)
            elif '거래대금' in row:
                trading_value = row['거래대금'] / 100000000
                trading_value_int = int(trading_value) if trading_value >= 1 else round(trading_value, 1)
            else:
                trading_value_int = 0
            
            # 상승 이유 (비어있음 - 사용자가 직접 입력)
            reason = ""
            
            # 키워드
            keyword = str(row.get('키워드', ''))
            
            ws.append([
                number,
                stock_name,
                closing_price,
                change_rate_str,
                trading_value_int,
                reason,
                keyword
            ])
        
        # 열 너비 조정 (이미지 양식에 맞게)
        column_widths = [8, 20, 12, 12, 15, 30, 30]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        
        # 행 높이 조정
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            ws.row_dimensions[row[0].row].height = 20
        
        # 데이터 정렬 (중앙 정렬)
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                if cell.column == 1:  # 번호
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                elif cell.column == 2:  # 종목명
                    cell.alignment = Alignment(horizontal='left', vertical='center')
                elif cell.column == 3:  # 종가
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                elif cell.column == 4:  # 등락률
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                elif cell.column == 5:  # 거래대금
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                elif cell.column == 6:  # 상승 이유
                    cell.alignment = Alignment(horizontal='left', vertical='center')
                elif cell.column == 7:  # 키워드
                    cell.alignment = Alignment(horizontal='left', vertical='center')
        
        # 등락률 열에 조건부 서식 (양수는 빨간색, 음수는 파란색)
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=4):
            for cell in row:
                if cell.value and isinstance(cell.value, str) and '+' in cell.value:
                    cell.fill = PatternFill(start_color='FFE6E6', end_color='FFE6E6', fill_type='solid')
                    cell.font = Font(color='FF0000', bold=True)
                elif cell.value and isinstance(cell.value, str) and '-' in cell.value:
                    cell.fill = PatternFill(start_color='E6F3FF', end_color='E6F3FF', fill_type='solid')
                    cell.font = Font(color='0000FF', bold=True)
        
        # 숫자 형식 적용
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=3, max_col=3):
            for cell in row:
                if cell.value:
                    cell.number_format = '#,##0'
        
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=5, max_col=5):
            for cell in row:
                if cell.value:
                    cell.number_format = '#,##0'
        
        wb.save(output_file)
    
    def previous_trading_day(self, date_str, market="KOSPI"):
        """
        이전 거래일 찾기
        
        Args:
            date_str: 날짜 문자열 (YYYYMMDD)
            market: 시장 ("KOSPI" 또는 "KOSDAQ")
        
        Returns:
            str: 이전 거래일 (YYYYMMDD)
        """
        d = datetime.strptime(date_str, "%Y%m%d")
        max_days = 30  # 최대 30일까지만 검색
        days_checked = 0
        
        while days_checked < max_days:
            d -= timedelta(days=1)
            prev = d.strftime("%Y%m%d")
            try:
                df = stock.get_market_ohlcv_by_ticker(prev, market=market)
                if df is not None and len(df) > 0:
                    return prev
            except:
                pass
            days_checked += 1
        
        # 30일 내에 거래일을 찾지 못한 경우
        raise ValueError(f"{date_str}로부터 30일 이내의 이전 거래일을 찾을 수 없습니다.")
    
    def get_krx_surge_stocks(self, date_str, min_rate=15.0):
        """
        KRX에서 15% 이상 급등한 종목 수집
        
        Args:
            date_str: 날짜 문자열 (YYYYMMDD)
            min_rate: 최소 등락률 (%)
        
        Returns:
            DataFrame: 급등 종목 정보 (종목명, 종가, 등락률, 거래대금 포함)
        """
        print(f"\n[KRX 데이터 수집] {date_str} 날짜의 {min_rate}% 이상 급등 종목 수집 중...")
        
        try:
            # 코스피와 코스닥 모두 수집
            markets = ["KOSPI", "KOSDAQ"]
            all_stocks = []
            
            for market in markets:
                try:
                    # 이전 거래일 찾기
                    try:
                        prev_date = self.previous_trading_day(date_str, market)
                    except ValueError as ve:
                        print(f"  ⚠ {market} 시장: {ve}")
                        continue
                    except Exception as e:
                        print(f"  ⚠ {market} 시장의 이전 거래일 찾기 오류: {e}")
                        continue
                    
                    # 당일 데이터
                    try:
                        today_df = stock.get_market_ohlcv_by_ticker(date_str, market=market)
                    except Exception as e:
                        print(f"  ⚠ {market} 시장의 {date_str} 데이터 조회 오류: {e}")
                        continue
                    
                    if today_df is None or len(today_df) == 0:
                        print(f"  ⚠ {market} 시장의 {date_str} 데이터가 없습니다.")
                        continue
                    
                    # 전일 데이터
                    try:
                        yesterday_df = stock.get_market_ohlcv_by_ticker(prev_date, market=market)
                    except Exception as e:
                        print(f"  ⚠ {market} 시장의 {prev_date} 데이터 조회 오류: {e}")
                        continue
                    
                    if yesterday_df is None or len(yesterday_df) == 0:
                        print(f"  ⚠ {market} 시장의 {prev_date} 데이터가 없습니다.")
                        continue
                    
                    # 데이터 컬럼 확인
                    if "종가" not in today_df.columns or "거래대금" not in today_df.columns:
                        print(f"  ⚠ {market} 시장의 데이터 컬럼이 올바르지 않습니다.")
                        continue
                    
                    if "종가" not in yesterday_df.columns:
                        print(f"  ⚠ {market} 시장의 전일 데이터 컬럼이 올바르지 않습니다.")
                        continue
                    
                    # 데이터 병합
                    try:
                        merged = today_df[["종가", "거래대금"]].join(
                            yesterday_df[["종가"]].rename(columns={"종가": "전일종가"}),
                            how="inner"
                        )
                        
                        if len(merged) == 0:
                            print(f"  ⚠ {market} 시장: 병합된 데이터가 없습니다.")
                            continue
                    except Exception as e:
                        print(f"  ⚠ {market} 시장 데이터 병합 오류: {e}")
                        continue
                    
                    # 0으로 나누기 방지
                    merged = merged[merged["전일종가"] > 0].copy()
                    
                    if len(merged) == 0:
                        print(f"  ⚠ {market} 시장: 유효한 전일 종가 데이터가 없습니다.")
                        continue
                    
                    # 등락률 계산
                    try:
                        merged["등락률(%)"] = (merged["종가"] / merged["전일종가"] - 1.0) * 100.0
                        merged["거래대금(억)"] = merged["거래대금"] / 1e8
                    except Exception as e:
                        print(f"  ⚠ {market} 시장 등락률 계산 오류: {e}")
                        continue
                    
                    # 임계값 이상 종목 필터링
                    gainers = merged[merged["등락률(%)"] >= min_rate].copy()
                    if len(gainers) == 0:
                        print(f"  ⚠ {market}: {min_rate}% 이상 급등 종목이 없습니다.")
                        continue
                    
                    gainers.sort_values("등락률(%)", ascending=False, inplace=True)
                    
                    # 종목명 추가 - 배치 처리로 성능 향상 및 버전 호환성 처리
                    stock_names = []
                    ticker_list = list(gainers.index)
                    
                    try:
                        # 모든 티커 리스트 가져오기
                        try:
                            all_tickers = stock.get_market_ticker_list(date_str, market=market)
                            if all_tickers is None or len(all_tickers) == 0:
                                raise ValueError("티커 리스트가 비어있습니다.")
                        except Exception as e:
                            print(f"  ⚠ {market} 티커 리스트 조회 오류: {e}")
                            all_tickers = []
                        
                        # 티커 이름 딕셔너리 생성 (한 번만 조회)
                        ticker_name_map = {}
                        if all_tickers:
                            for t in all_tickers:
                                try:
                                    ticker_str = str(t).zfill(6)
                                    # 버전별 호환성 처리
                                    name = None
                                    try:
                                        # 방법 1: 날짜 파라미터 포함 (최신 버전)
                                        name = stock.get_market_ticker_name(t, date_str)
                                    except TypeError:
                                        # 방법 2: 날짜 파라미터 없이 (구 버전)
                                        try:
                                            name = stock.get_market_ticker_name(t)
                                        except:
                                            # 방법 3: 문자열로 변환하여 시도
                                            try:
                                                name = stock.get_market_ticker_name(ticker_str, date_str)
                                            except:
                                                try:
                                                    name = stock.get_market_ticker_name(ticker_str)
                                                except:
                                                    pass
                                    except Exception:
                                        pass
                                    
                                    if name:
                                        ticker_name_map[ticker_str] = name
                                except Exception:
                                    continue
                        
                        # 종목명 매핑
                        for ticker in ticker_list:
                            ticker_str = str(ticker).zfill(6)
                            name = ticker_name_map.get(ticker_str)
                            
                            # 매핑에 없으면 직접 조회 시도
                            if not name:
                                # Lambda 클로저 문제 해결: 각 변수를 명시적으로 전달
                                def try_get_name(ts, ds):
                                    """종목명 조회 헬퍼 함수"""
                                    methods = [
                                        lambda: stock.get_market_ticker_name(ts, ds),
                                        lambda: stock.get_market_ticker_name(ts),
                                        lambda: stock.get_market_ticker_name(int(ts), ds),
                                        lambda: stock.get_market_ticker_name(int(ts)),
                                    ]
                                    for method in methods:
                                        try:
                                            result = method()
                                            if result:
                                                return result
                                        except:
                                            continue
                                    return None
                                
                                try:
                                    name = try_get_name(ticker_str, date_str)
                                except:
                                    pass
                            
                            # 모든 방법이 실패하면 종목코드 사용
                            if not name:
                                name = f"종목코드_{ticker_str}"
                            
                            stock_names.append(name)
                            
                    except Exception as e:
                        print(f"  ⚠ 종목명 조회 중 오류: {e}")
                        import traceback
                        traceback.print_exc()
                        # 오류 발생 시 종목코드만 사용
                        stock_names = [f"종목코드_{str(t).zfill(6)}" for t in ticker_list]
                    
                    gainers["종목명"] = stock_names
                    gainers["종목코드"] = [str(t).zfill(6) for t in ticker_list]  # 인덱스 대신 리스트 사용
                    gainers["현재가"] = gainers["종가"]  # 호환성을 위해
                    # 거래대금 처리: 원본 데이터가 원 단위이므로 그대로 사용
                    # 이미 "거래대금" 컬럼이 있으므로 그대로 사용
                    if "거래대금" not in gainers.columns and "거래대금(억)" in gainers.columns:
                        gainers["거래대금"] = gainers["거래대금(억)"] * 1e8  # 억 단위를 원 단위로 변환
                    
                    all_stocks.append(gainers)
                    print(f"  ✓ {market}: {len(gainers)}개 급등 종목 발견")
                    
                except Exception as e:
                    print(f"  ✗ {market} 시장 데이터 수집 오류: {e}")
                    continue
            
            if all_stocks:
                # 인덱스를 유지하면서 병합
                result_df = pd.concat(all_stocks, ignore_index=True)
                # 인덱스가 리셋되었으므로 종목코드 컬럼이 이미 있음
                print(f"  ✓ 총 {len(result_df)}개 급등 종목 수집 완료")
                return result_df
            else:
                print("  ✗ 수집된 종목이 없습니다.")
                return pd.DataFrame()
                
        except Exception as e:
            print(f"  ✗ KRX 데이터 수집 오류: {e}")
            import traceback
            traceback.print_exc()
            return pd.DataFrame()
    
    def _parse_number(self, text):
        """텍스트에서 숫자 추출"""
        if not text:
            return 0
        # 쉼표 제거 후 숫자만 추출
        numbers = re.findall(r'\d+', text.replace(',', ''))
        if numbers:
            return int(''.join(numbers))
        return 0
    
    def run_full_analysis(self):
        """전체 분석 실행"""
        print("=" * 60)
        print("주식 쉐도잉 공부법 - 전체 분석 시작")
        print("=" * 60)
        
        # 1. KRX에서 급등주 수집 (15% 이상)
        krx_df = self.get_krx_surge_stocks(self.target_date, min_rate=15.0)
        
        if krx_df.empty:
            print("\n✗ KRX에서 수집된 종목이 없습니다.")
            return
        
        print(f"\n[통합] 총 {len(krx_df)}개 종목 수집 완료")
        
        # 2. 키워드 분석 (선택적 - 시간이 오래 걸릴 수 있음)
        use_keyword_analysis = input("\n키워드 분석을 수행하시겠습니까? (y/n, 기본값: n): ").strip().lower()
        if use_keyword_analysis == 'y':
            analyzed_df = self.analyze_all_stocks(krx_df)
        else:
            analyzed_df = krx_df.copy()
            analyzed_df['키워드'] = ''  # 빈 키워드 추가
        
        # 3. 쉐도잉 데이터 저장 (이미지 양식에 맞게)
        shadowing_file = f'shadowing_data_{self.today}.xlsx'
        self.save_shadowing_data(analyzed_df, shadowing_file)
        print(f"\n  ✓ 쉐도잉 데이터 저장: {shadowing_file}")
        
        # 4. 추가 분석 파일 생성 여부 확인
        create_additional = input("\n키워드 캘린더와 백과사전도 생성하시겠습니까? (y/n, 기본값: n): ").strip().lower()
        
        if create_additional == 'y':
            # 키워드 분석이 안 된 경우 다시 수행
            if analyzed_df['키워드'].isna().all() or (analyzed_df['키워드'] == '').all():
                print("\n키워드 분석을 수행합니다...")
                analyzed_df = self.analyze_all_stocks(analyzed_df)
            
            # 키워드 캘린더 생성
            self.create_keyword_calendar(analyzed_df, f'keyword_calendar_{self.today}.xlsx')
            
            # 키워드 백과사전 생성
            self.create_keyword_encyclopedia(analyzed_df, 'keyword_encyclopedia.xlsx')
            
            # 월간 캘린더 생성 (기존 일간 캘린더가 있는 경우)
            self.create_monthly_calendar()
        
        print("\n" + "=" * 60)
        print("주식 쉐도잉 분석 완료!")
        print("=" * 60)
        print(f"\n생성된 파일:")
        print(f"  1. {shadowing_file} - 쉐도잉 원본 데이터")
        if create_additional == 'y':
            print(f"  2. keyword_calendar_{self.today}.xlsx - 일간 키워드 캘린더")
            print(f"  3. keyword_encyclopedia.xlsx - 키워드 백과사전")
            print(f"  4. monthly_keyword_calendar.xlsx - 월간 키워드 캘린더 (있는 경우)")
        print("\n※ 키워드 백과사전의 차트는 구글 스프레드시트에서 =IMAGE() 함수로 표시됩니다.")
        print("※ 매일 실행하여 데이터를 쌓아가면 더 정확한 분석이 가능합니다.")


def main():
    """메인 실행 함수"""
    print("=" * 60)
    print("주식 쉐도잉 공부법 프로그램")
    print("=" * 60)
    print("\nKRX에서 추출할 날짜를 입력해주세요.")
    print("형식: YYYYMMDD (예: 20250107)")
    print("또는 Enter를 누르면 오늘 날짜를 사용합니다.")
    
    date_input = input("\n날짜 입력: ").strip()
    
    if date_input:
        # 날짜 형식 검증
        if len(date_input) == 8 and date_input.isdigit():
            try:
                # 날짜 유효성 검사
                datetime.strptime(date_input, "%Y%m%d")
                target_date = date_input
            except ValueError:
                print("잘못된 날짜 형식입니다. 오늘 날짜를 사용합니다.")
                target_date = None
        else:
            print("잘못된 날짜 형식입니다. YYYYMMDD 형식으로 입력해주세요.")
            print("오늘 날짜를 사용합니다.")
            target_date = None
    else:
        target_date = None
    
    analyzer = StockShadowingAnalyzer(target_date=target_date)
    analyzer.run_full_analysis()


if __name__ == "__main__":
    main()

