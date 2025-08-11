import sqlite3
import pandas as pd
import json
from datetime import datetime, timedelta
from pathlib import Path

class GameRevenueAnalyzer:
    """
    ComeOn Group Case 2 Solution: Daily Net Revenue Analysis
    Fixed version that handles dynamic schema based on actual Excel structure
    """
    
    def __init__(self, excel_file_path='ComeOn-DataSet.xlsx'):
        self.db_path = ':memory:'
        self.conn = None
        self.excel_file_path = excel_file_path
        
    def connect_db(self):
        """Create SQLite connection"""
        self.conn = sqlite3.connect(self.db_path)
        self.conn.execute("PRAGMA foreign_keys = ON")
        return self.conn
    
    def create_tables_dynamically(self, excel_data):
        """
        Create tables dynamically based on actual Excel structure
        This approach avoids column mismatch errors
        """
        
        for sheet_name, df in excel_data.items():
            df.columns = df.columns.str.strip().str.replace(' ', '_')
            
            df.head(0).to_sql(sheet_name, self.conn, if_exists='replace', index=False)
    
    def load_excel_data(self):
        """Load data from Excel file into SQLite tables with dynamic schema handling"""
        
        excel_data = pd.read_excel(self.excel_file_path, sheet_name=None)
        
        self.create_tables_dynamically(excel_data)
        
        for sheet_name, df in excel_data.items():
            df.columns = df.columns.str.strip().str.replace(' ', '_')
            
            df.to_sql(sheet_name, self.conn, if_exists='append', index=False)
            
            print(f"Loaded {len(df)} records into {sheet_name}")
        
        print("All data loaded successfully!")
        return excel_data
    
    def parse_transaction_amount(self, details_json, amount_field):
        """
        Extract actual transaction amount from details JSON field
        """
        try:
            if details_json and str(details_json).strip() and str(details_json) != 'nan':
                clean_details = str(details_json).replace('\\"', '"').replace('\\\\', '\\')
                
                if clean_details.startswith('"') and clean_details.endswith('"'):
                    clean_details = clean_details[1:-1]
                
                parsed = json.loads(clean_details)
                
                return float(parsed.get('amount', 0))
            else:
                return float(amount_field) if amount_field and str(amount_field) != 'nan' else 0.0
                
        except (json.JSONDecodeError, ValueError, TypeError) as e:
            return float(amount_field) if amount_field and str(amount_field) != 'nan' else 0.0
    
    def calculate_daily_net_revenue(self, target_month=None, target_year=None):
        """
        Calculate daily Net Revenue by game for ComeOn brand
        Uses actual data structure from Excel file
        """
        
        if target_month is None:
            target_month = 6
        if target_year is None:
            target_year = 2014
        
        query = '''
        SELECT 
            gt.game_transaction_id,
            gt.game_id,
            gt.transaction_type,
            gt.transaction_time,
            gt.amount as amount_field,
            gt.details,
            gt.domain,
            gt.round_id,
            DATE(gt.transaction_time) as transaction_date,
            g.name as game_name,
            g.vendor
        FROM tbl_game_transactions gt
        LEFT JOIN tbl_games g ON gt.game_id = g.game_id
        WHERE gt.domain = 'comeon'
            AND gt.transaction_status = 'ok'
            AND strftime('%Y', gt.transaction_time) = ?
            AND strftime('%m', gt.transaction_time) = ?
        ORDER BY gt.transaction_time
        '''
        
        transactions_df = pd.read_sql_query(query, self.conn, params=[str(target_year), f"{target_month:02d}"])
        
        if transactions_df.empty:
            return pd.DataFrame()
        
        print(f"Found {len(transactions_df)} transactions for analysis")
        
        transactions_df['actual_amount'] = transactions_df.apply(
            lambda row: self.parse_transaction_amount(row['details'], row['amount_field']), 
            axis=1
        )
        
        daily_revenue = []
        
        grouped = transactions_df.groupby(['transaction_date', 'game_id'])
        
        for (date, game_id), group in grouped:
            bet_transactions = group[group['transaction_type'] == 'bet']
            win_transactions = group[group['transaction_type'] == 'win']
            
            total_bet = bet_transactions['actual_amount'].sum()
            total_win = win_transactions['actual_amount'].sum()
            net_revenue = total_bet - total_win
            
            game_name = group['game_name'].iloc[0] if pd.notna(group['game_name'].iloc[0]) else game_id
            vendor = group['vendor'].iloc[0] if pd.notna(group['vendor'].iloc[0]) else 'Unknown'
            
            daily_revenue.append({
                'transaction_date': date,
                'game_id': game_id,
                'game_name': game_name,
                'vendor': vendor,
                'total_bet_amount': total_bet,
                'total_win_amount': total_win,
                'net_revenue': net_revenue,
                'bet_count': len(bet_transactions),
                'win_count': len(win_transactions)
            })
        
        result_df = pd.DataFrame(daily_revenue)
        
        if not result_df.empty:
            result_df = result_df.sort_values(['transaction_date', 'net_revenue'], ascending=[True, False])
            
            result_df['daily_rank'] = result_df.groupby('transaction_date')['net_revenue'].rank(
                method='dense', ascending=False
            ).astype(int)
        
        return result_df
    
    def display_results(self, df):
        """Display the results in a formatted way"""
        
        if df.empty:
            print("No results to display.")
            return
        
        print("\n" + "="*80)
        print("COMEON BRAND - DAILY NET REVENUE BY GAME (MONTH TO DATE)")
        print("="*80)
        
        for date in sorted(df['transaction_date'].unique()):
            date_data = df[df['transaction_date'] == date].sort_values('net_revenue', ascending=False)
            
            print(f"\n📅 {date}")
            print("-" * 80)
            print(f"{'Rank':<4} {'Game Name':<30} {'Vendor':<10} {'Bet €':<8} {'Win €':<8} {'Net €':<8} {'Bets':<5} {'Wins':<5}")
            print("-" * 80)
            
            for _, row in date_data.iterrows():
                game_name_truncated = str(row['game_name'])[:29] if len(str(row['game_name'])) > 29 else str(row['game_name'])
                vendor_truncated = str(row['vendor'])[:9] if len(str(row['vendor'])) > 9 else str(row['vendor'])
                
                print(f"{row['daily_rank']:<4} {game_name_truncated:<30} {vendor_truncated:<10} "
                      f"{row['total_bet_amount']:<8.0f} {row['total_win_amount']:<8.0f} "
                      f"{row['net_revenue']:<8.0f} {row['bet_count']:<5} {row['win_count']:<5}")
        
        print("\n" + "="*80)
        print("SUMMARY STATISTICS")
        print("="*80)
        total_bet = df['total_bet_amount'].sum()
        total_win = df['total_win_amount'].sum()
        total_net = df['net_revenue'].sum()
        total_games = df['game_id'].nunique()
        total_days = df['transaction_date'].nunique()
        
        print(f"Total Bet Amount: €{total_bet:,.0f}")
        print(f"Total Win Amount: €{total_win:,.0f}")
        print(f"Total Net Revenue: €{total_net:,.0f}")
        print(f"Unique Games: {total_games}")
        print(f"Days Analyzed: {total_days}")
        if total_days > 0:
            print(f"Average Daily Net Revenue: €{total_net/total_days:,.0f}")
    
    def display_top_games(self, df):
        """Display top performing games overall"""
        if df.empty:
            return
            
        print("\n" + "="*60)
        print("TOP 10 GAMES BY TOTAL NET REVENUE (MTD)")
        print("="*60)
        
        top_games = df.groupby(['game_id', 'game_name', 'vendor']).agg({
            'net_revenue': 'sum',
            'total_bet_amount': 'sum',
            'total_win_amount': 'sum',
            'bet_count': 'sum',
            'win_count': 'sum'
        }).reset_index().sort_values('net_revenue', ascending=False).head(10)
        
        for i, row in top_games.iterrows():
            game_name_truncated = str(row['game_name'])[:25] if len(str(row['game_name'])) > 25 else str(row['game_name'])
            print(f"{i+1:2d}. {game_name_truncated:<27} | Net: €{row['net_revenue']:>6.0f} | "
                  f"Bets: €{row['total_bet_amount']:>6.0f} | Wins: €{row['total_win_amount']:>6.0f}")
    
    def run_analysis(self):
        """Main method to run the complete analysis"""
        
        print("ComeOn Group - Case 2: Daily Net Revenue Analysis")
        print("=" * 60)
        
        try:
            self.connect_db()
            
            excel_data = self.load_excel_data()
            
            results_df = self.calculate_daily_net_revenue()
            
            self.display_results(results_df)
            
            self.display_top_games(results_df)
            
            if not results_df.empty:
                output_file = 'comeon_daily_net_revenue.csv'
                results_df.to_csv(output_file, index=False)
            
            return results_df
            
        except Exception as e:
            print(f"Error during analysis: {str(e)}")
            import traceback
            traceback.print_exc()
            raise
        
        finally:
            if self.conn:
                self.conn.close()

if __name__ == "__main__":
    analyzer = GameRevenueAnalyzer('ComeOn-DataSet.xlsx')
    
    results = analyzer.run_analysis()