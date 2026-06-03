"""
Quick SMTP relay test. Run this before scheduling the monitor to confirm
that your mail server is reachable and the sender address is accepted.
"""
import smtplib
import datetime

smtp_server = 'smtp.yourcompany.com'   # your internal SMTP relay
smtp_port   = 587
sender      = 'monitor@yourcompany.com'
recipient   = 'recipient@yourcompany.com'

now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
msg = (
    f'From: {sender}\r\n'
    f'To: {recipient}\r\n'
    f'Subject: Exchange Width Monitor - SMTP Test\r\n'
    f'\r\n'
    f'SMTP test from YOUR_HOSTNAME at {now}.\r\n'
    f'If you received this, SMTP relay is working from this machine.'
)

try:
    server = smtplib.SMTP()
    server.connect(smtp_server, smtp_port)
    server.sendmail(sender, [recipient], msg)
    server.close()
    print('OK -- test email sent to', recipient)
except Exception as e:
    print('FAILED:', e)
