Gmail it is. Here's the step-by-step:

  ---
  Step 1: Enable 2-Step Verification (if not already on)

  1. Go to https://myaccount.google.com
  2. Click Security in the left sidebar
  3. Under "How you sign in to Google", click 2-Step Verification
  4. Follow the prompts to turn it on (required before App Passwords work)

  ---
  Step 2: Create an App Password

  1. Still in Security, search for or scroll to App passwords (it only appears after 2-Step Verification is
  on)
  2. Click App passwords
  3. Under "App name", type something like 客語堂PPT or Church PPT  ---> (客語堂PPT)、(zlxcyfudigwqgsvm)
  4. Click Create
  5. Google shows you a 16-character password (like abcd efgh ijkl mnop) — copy it now, it won't be shown
  again

  ---
  Step 3: Enter Settings in the App

  Open the GUI (python3 gui.py), then go to 設定 → 電子郵件設定… and fill in:

 Field              Value                               
 SMTP 伺服器        smtp.gmail.com                                                  
 SMTP 埠            587                                                             
 寄件人信箱         your Gmail address (e.g. you@gmail.com)                         
 SMTP 密碼          the 16-character App Password from Step 2 (spaces don't matter) 
 收件人             email addresses to send to, comma-separated                     

  Click OK — the settings are saved to .env and you're done.

  ---
  Let me know if you hit any snag at any of these steps.


How to use it? (客語堂PPT)、(zlxc yfud igwq gsvm)

Go to the settings for your Google Account in the application or device you are trying to set up. Replace your password with the 16-character password shown above.
Just like your normal password, this app password grants complete access to your Google Account. You won't need to remember it, so don't write it down or share it with anyone.