# automate email sending - 2025/8/29
# 自動派報 - 以設定的排程表決定實驗室狀態，並寄送郵件通知
# 程式以工作排程器每天執行，自行檢查各群組的排程設定，決定是否發送郵件
# -*- coding: utf-8 -*-


# 重新編寫自動發送信件程式，依據需求
import win32com.client as win32
import csv
import datetime
import logging
import os

def setup_logging():
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler('automate-email.log', encoding='utf-8'),
            logging.StreamHandler()
        ]
    )
    logger = logging.getLogger(__name__)
    logger.info("=" * 60)
    logger.info("新的程序執行會話開始")
    return logger

def read_csv_group_vars(csv_file):
    """讀取CSV，回傳 {群組名稱: {變數名稱: 變數內容}}"""
    groups = {}
    with open(csv_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            topic = row['topic'].strip()
            item = row['item'].strip()
            value = row['value'].strip().strip("'\"")
            if topic not in groups:
                groups[topic] = {}
            groups[topic][item] = value
    return groups

def today_weekday():
    # 回傳今天是星期幾 (英文小寫)
    return datetime.datetime.now().strftime('%A').lower()

def check_outlook():
    try:
        return win32.GetActiveObject('Outlook.Application')
    except:
        try:
            return win32.Dispatch('Outlook.Application')
        except Exception as e:
            return None

def send_mail_by_outlook(vars, logger):
    outlook = check_outlook()
    if not outlook:
        logger.error('無法啟動Outlook，請確認已安裝並啟動Outlook')
        return False
    mail = outlook.CreateItem(0)
    mail.To = vars.get('to', '')
    mail.CC = vars.get('cc', '')
    mail.BCC = vars.get('bcc', '')
    mail.Subject = vars.get('subject', '')
    mail.Sender = vars.get('sender', '') if vars.get('sender') else None
    # 處理附件
    attachments = vars.get('attachment', '')
    if attachments:
        for att in attachments.split(';'):
            att = att.strip()
            if att:
                if os.path.exists(att):
                    mail.Attachments.Add(att)
                    logger.info(f"已添加附件: {att}")
                else:
                    logger.warning(f"附件不存在: {att}")
    # 處理body
    body_file = vars.get('body', '')
    if not body_file or not os.path.exists(body_file):
        logger.error(f"找不到樣本檔案: {body_file}")
        return False
    with open(body_file, 'r', encoding='utf-8') as f:
        body = f.read()
    # 變數替換
    for k, v in vars.items():
        if k not in ['switch','schedule','sender','to','cc','bcc','subject','body','attachment']:
            body = body.replace(f'%{k}%', v)
    mail.HTMLBody = body
    try:
        mail.Send()
        logger.info(f"郵件已成功發送給: {vars.get('to','')}")
        return True
    except Exception as e:
        logger.error(f"發送郵件失敗: {e}")
        return False

def main():
    logger = setup_logging()
    logger.info("=== 自動發送信件程式 啟動 ===")
    csv_file = 'automate-email_content.csv'
    if not os.path.exists(csv_file):
        logger.error(f"找不到CSV檔案: {csv_file}")
        return
    groups = read_csv_group_vars(csv_file)
    today = today_weekday()
    for group, vars in groups.items():
        sw = vars.get('switch', '0')
        schedule = vars.get('schedule', '').lower()
        if sw != '1':
            logger.info(f"群組 {group} 未啟用 (switch!=1)，略過")
            continue
        if schedule and today != schedule:
            logger.info(f"群組 {group} 排程為 {schedule}，今天是 {today}，略過")
            continue
        logger.info(f"開始處理群組: {group}")
        result = send_mail_by_outlook(vars, logger)
        if result:
            logger.info(f"群組 {group} 郵件發送成功")
        else:
            logger.error(f"群組 {group} 郵件發送失敗")
    logger.info("=== 執行結束 ===")

if __name__ == "__main__":
    main()
