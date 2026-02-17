#!/usr/bin/env python3
"""
トリファビジネス 週次レポート自動生成スクリプト
Google Sheets「売上モニタリング」シートからデータを取得し、Slackに週次レポートを投稿します
"""

import os
import json
import requests
from datetime import datetime
from typing import Dict, Any
import gspread
from oauth2client.service_account import ServiceAccountCredentials


class TrifaBusinessReporter:
    """トリファビジネスの週次レポート生成クラス"""
    
    def __init__(self):
        """初期化: 環境変数から設定を読み込み"""
        self.slack_webhook_url = os.environ.get('SLACK_WEBHOOK_URL')
        self.spreadsheet_id = os.environ.get('GOOGLE_SPREADSHEET_ID')
        self.sheet_name = os.environ.get('SHEET_NAME', '売上モニタリング')
        
        # Google Sheets認証情報（JSON形式）
        creds_json = os.environ.get('GOOGLE_CREDENTIALS_JSON')
        if creds_json:
            self.creds_dict = json.loads(creds_json)
        else:
            raise ValueError("GOOGLE_CREDENTIALS_JSON環境変数が設定されていません")
        
        self.worksheet = None
    
    def authenticate_google_sheets(self):
        """Google Sheets APIの認証"""
        scope = [
            'https://spreadsheets.google.com/feeds',
            'https://www.googleapis.com/auth/drive'
        ]
        credentials = ServiceAccountCredentials.from_json_keyfile_dict(
            self.creds_dict, scope
        )
        client = gspread.authorize(credentials)
        return client
    
    def fetch_data_from_sheets(self):
        """Google Sheetsからデータを取得"""
        print("📊 Google Sheetsからデータを取得中...")
        client = self.authenticate_google_sheets()
        spreadsheet = client.open_by_key(self.spreadsheet_id)
        self.worksheet = spreadsheet.worksheet(self.sheet_name)
        print(f"✓ シート '{self.sheet_name}' を開きました")
        return self.worksheet
    
    def get_cell_value(self, cell_address: str):
        """特定のセルの値を取得"""
        try:
            value = self.worksheet.acell(cell_address).value
            if value and value.startswith('¥'):
                # 金額表記から数値に変換
                return int(value.replace('¥', '').replace(',', ''))
            elif value and value.replace(',', '').isdigit():
                return int(value.replace(',', ''))
            return value
        except:
            return None
    
    def extract_metrics(self) -> Dict[str, Any]:
        """スプレッドシートから最新メトリクスを抽出"""
        print("📈 メトリクスを抽出中...")
        
        from datetime import datetime
        from collections import defaultdict
        
        # 全データを取得
        all_values = self.worksheet.get_all_values()
        
        # 成長率計算用の関数
        def calc_growth(latest, prev):
            if prev and prev > 0:
                return ((latest - prev) / prev) * 100
            return 0
        
        # 管理画面モデルのデータを集計（A列〜E列、8行目〜）
        # A: 年月, B: 企業名, C: user, D: amount, E: arpu
        admin_data = defaultdict(lambda: {'companies': set(), 'users': 0, 'amount': 0})
        
        for i, row in enumerate(all_values[8:], start=9):  # 8行目（index 8）から開始
            if len(row) < 5:
                continue
            
            year_month = row[0].strip() if row[0] else ''
            company = row[1].strip() if row[1] else ''
            users = row[2].strip() if row[2] else '0'
            amount = row[3].strip() if row[3] else '¥0'
            
            if not year_month or year_month == '':
                break  # データの終わり
            
            # 年月のフォーマット調整（2024/12 → 2024/12）
            try:
                # ユーザー数と金額を数値に変換
                users_int = int(users) if users.isdigit() else 0
                amount_int = int(amount.replace('¥', '').replace(',', '')) if amount != '¥0' else 0
                
                admin_data[year_month]['companies'].add(company)
                admin_data[year_month]['users'] += users_int
                admin_data[year_month]['amount'] += amount_int
            except (ValueError, AttributeError):
                continue
        
        # クーポンモデルのデータを集計（AE列〜AL列、9行目〜）
        # AE: 種類, AF: クーポン名, AG: クーポンコード, AH: 月, AI: 登録者, AJ: 使用回数, AK: 使用者, AL: 収益額
        coupon_data = defaultdict(lambda: {'revenue': 0, 'users': 0})
        
        # AE列は列番号30（0-indexed）
        for i, row in enumerate(all_values[8:], start=9):  # 9行目から開始
            if len(row) < 38:  # AL列まで（38列目）
                continue
            
            month = row[33].strip() if len(row) > 33 and row[33] else ''  # AH列（33番目）
            revenue = row[37].strip() if len(row) > 37 and row[37] else '¥0'  # AL列（37番目）
            
            if not month or month == '':
                continue
            
            try:
                revenue_int = int(revenue.replace('¥', '').replace(',', '')) if revenue and revenue != '¥0' else 0
                coupon_data[month]['revenue'] += revenue_int
            except (ValueError, AttributeError):
                continue
        
        # 最新月と先月を決定（データから自動取得）
        admin_months = sorted([m for m in admin_data.keys() if m], reverse=True)
        latest_month = admin_months[0] if admin_months else '2026/02'
        prev_month = admin_months[1] if len(admin_months) > 1 else '2026/01'
        
        # メトリクスの取得
        admin_latest = admin_data[latest_month]
        admin_prev = admin_data[prev_month]
        
        active_companies_latest = len(admin_latest['companies'])
        active_companies_prev = len(admin_prev['companies'])
        
        total_users_latest = admin_latest['users']
        total_users_prev = admin_prev['users']
        
        admin_revenue_latest = admin_latest['amount']
        admin_revenue_prev = admin_prev['amount']
        
        coupon_revenue_latest = coupon_data[latest_month]['revenue']
        coupon_revenue_prev = coupon_data[prev_month]['revenue']
        
        total_revenue_latest = admin_revenue_latest + coupon_revenue_latest
        total_revenue_prev = admin_revenue_prev + coupon_revenue_prev
        
        metrics = {
            'latest_month': latest_month,
            'prev_month': prev_month,
            
            # 稼働社数
            'active_companies_latest': active_companies_latest,
            'active_companies_prev': active_companies_prev,
            'active_companies_growth': calc_growth(
                active_companies_latest, 
                active_companies_prev
            ),
            
            # 利用人数
            'total_users_latest': total_users_latest,
            'total_users_prev': total_users_prev,
            'total_users_growth': calc_growth(
                total_users_latest,
                total_users_prev
            ),
            
            # 合計金額（全体）
            'total_revenue_latest': total_revenue_latest,
            'total_revenue_prev': total_revenue_prev,
            'total_revenue_growth': calc_growth(
                total_revenue_latest,
                total_revenue_prev
            ),
            
            # 管理画面モデル売上
            'admin_revenue_latest': admin_revenue_latest,
            'admin_revenue_prev': admin_revenue_prev,
            'admin_revenue_growth': calc_growth(
                admin_revenue_latest,
                admin_revenue_prev
            ),
            
            # クーポンモデル売上
            'coupon_revenue_latest': coupon_revenue_latest,
            'coupon_revenue_prev': coupon_revenue_prev,
            'coupon_revenue_growth': calc_growth(
                coupon_revenue_latest,
                coupon_revenue_prev
            ),
        }
        
        print("✓ メトリクス抽出完了")
        print(f"  - 対象月: {latest_month} (前月: {prev_month})")
        print(f"  - 稼働社数: {metrics['active_companies_latest']}社 (前月比: {metrics['active_companies_growth']:+.1f}%)")
        print(f"  - 利用人数: {metrics['total_users_latest']}人 (前月比: {metrics['total_users_growth']:+.1f}%)")
        print(f"  - 合計金額: ¥{metrics['total_revenue_latest']:,} (前月比: {metrics['total_revenue_growth']:+.1f}%)")
        print(f"    - 管理画面: ¥{metrics['admin_revenue_latest']:,}")
        print(f"    - クーポン: ¥{metrics['coupon_revenue_latest']:,}")
        
        return metrics
    
    def create_slack_message(self, metrics: Dict[str, Any]) -> Dict:
        """Slack投稿用のメッセージを作成"""
        print("💬 Slackメッセージを作成中...")
        
        # 成長率の絵文字
        def get_trend_emoji(growth):
            if growth > 5:
                return "📈"
            elif growth < -5:
                return "📉"
            else:
                return "➡️"
        
        # アラート判定
        alerts = []
        if metrics['total_revenue_growth'] < -10:
            alerts.append("⚠️ 売上が前月比10%以上減少しています")
        if metrics['active_companies_latest'] < metrics['active_companies_prev']:
            alerts.append("⚠️ 稼働社数が減少しています")
        
        alert_section = ""
        if alerts:
            alert_section = "\n\n*🚨 アラート*\n" + "\n".join(alerts)
        
        # Slack Block Kit形式のメッセージ
        blocks = [
            {
                "type": "header",
                "text": {
                    "type": "plain_text",
                    "text": "📊 トリファビジネス 週次レポート",
                    "emoji": True
                }
            },
            {
                "type": "section",
                "text": {
                    "type": "mrkdwn",
                    "text": f"*対象月:* {metrics['latest_month']} (前月: {metrics['prev_month']})"
                }
            },
            {
                "type": "divider"
            },
            {
                "type": "section",
                "text": {
                    "type": "mrkdwn",
                    "text": "*📊 主要メトリクス*"
                }
            },
            {
                "type": "section",
                "fields": [
                    {
                        "type": "mrkdwn",
                        "text": f"*🏢 稼働社数*\n{metrics['active_companies_latest']}社\n{get_trend_emoji(metrics['active_companies_growth'])} 前月比: *{metrics['active_companies_growth']:+.1f}%*"
                    },
                    {
                        "type": "mrkdwn",
                        "text": f"*👥 利用人数*\n{metrics['total_users_latest']}人\n{get_trend_emoji(metrics['total_users_growth'])} 前月比: *{metrics['total_users_growth']:+.1f}%*"
                    }
                ]
            },
            {
                "type": "divider"
            },
            {
                "type": "section",
                "text": {
                    "type": "mrkdwn",
                    "text": "*💰 売上サマリー*"
                }
            },
            {
                "type": "section",
                "fields": [
                    {
                        "type": "mrkdwn",
                        "text": f"*合計金額*\n¥{metrics['total_revenue_latest']:,}\n{get_trend_emoji(metrics['total_revenue_growth'])} 前月比: *{metrics['total_revenue_growth']:+.1f}%*"
                    },
                    {
                        "type": "mrkdwn",
                        "text": f"*前月実績*\n¥{metrics['total_revenue_prev']:,}"
                    }
                ]
            },
            {
                "type": "section",
                "fields": [
                    {
                        "type": "mrkdwn",
                        "text": f"*管理画面モデル*\n¥{metrics['admin_revenue_latest']:,}\n{get_trend_emoji(metrics['admin_revenue_growth'])} 前月比: *{metrics['admin_revenue_growth']:+.1f}%*"
                    },
                    {
                        "type": "mrkdwn",
                        "text": f"*クーポンモデル*\n¥{metrics['coupon_revenue_latest']:,}\n{get_trend_emoji(metrics['coupon_revenue_growth'])} 前月比: *{metrics['coupon_revenue_growth']:+.1f}%*"
                    }
                ]
            }
        ]
        
        if alert_section:
            blocks.append({
                "type": "section",
                "text": {
                    "type": "mrkdwn",
                    "text": alert_section
                }
            })
        
        blocks.append({
            "type": "divider"
        })
        
        blocks.append({
            "type": "context",
            "elements": [
                {
                    "type": "mrkdwn",
                    "text": f"📅 生成日時: {datetime.now().strftime('%Y/%m/%d %H:%M')} | 📄 データソース: {self.sheet_name}"
                }
            ]
        })
        
        message = {
            "blocks": blocks,
            "text": "トリファビジネス 週次レポート"  # フォールバック用
        }
        
        print("✓ メッセージ作成完了")
        return message
    
    def post_to_slack(self, message: Dict):
        """Slackにメッセージを投稿"""
        print("📤 Slackに投稿中...")
        
        if not self.slack_webhook_url:
            raise ValueError("SLACK_WEBHOOK_URL環境変数が設定されていません")
        
        response = requests.post(
            self.slack_webhook_url,
            json=message,
            headers={'Content-Type': 'application/json'}
        )
        
        if response.status_code == 200:
            print("✓ Slackへの投稿が完了しました!")
        else:
            print(f"❌ Slack投稿エラー: {response.status_code} - {response.text}")
            raise Exception(f"Slack投稿に失敗しました: {response.text}")
    
    def run(self):
        """レポート生成の全プロセスを実行"""
        print("\n" + "="*60)
        print("🚀 トリファビジネス週次レポート生成開始")
        print("="*60 + "\n")
        
        try:
            # 1. データ取得
            self.fetch_data_from_sheets()
            
            # 2. メトリクス抽出
            metrics = self.extract_metrics()
            
            # 3. Slackメッセージ作成
            message = self.create_slack_message(metrics)
            
            # 4. Slackに投稿
            self.post_to_slack(message)
            
            print("\n" + "="*60)
            print("✅ レポート生成・投稿が正常に完了しました!")
            print("="*60 + "\n")
            
        except Exception as e:
            print(f"\n❌ エラーが発生しました: {str(e)}")
            import traceback
            traceback.print_exc()
            raise


def main():
    """メイン関数"""
    reporter = TrifaBusinessReporter()
    reporter.run()


if __name__ == "__main__":
    main()
