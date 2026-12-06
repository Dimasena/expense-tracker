# iPhone Shortcuts

Script link (used below):
https://script.google.com/macros/s/AKfycbzgcjb4IdKOg30fFWrZTJKJ_3ETm_ViA7F_hlC-80jK78E-HjPdm0_2rus67wTgseo/exec

## 1. Apple Pay → logged automatically
Shortcuts → Automation → + → **Wallet** → pick your cards → **Run Immediately** → Next → New Blank Automation.
Actions:
1. **URL Encode** → tap the field → Shortcut Input → tap it → **Merchant**
2. **URL Encode** → Shortcut Input → **Amount**
3. **Text**: `<script link>?type=Expense&name=` + [URL Encoded Text #1] + `&amount=` + [URL Encoded Text #2]
4. **Get Contents of URL** (input: the Text)
5. **Show Notification** → "Logged " + [Merchant] + " " + [Amount]

## 2. Kaspi QR → site opens when you close Kaspi
Shortcuts → Automation → + → **App** → Kaspi.kz → **Is Closed** (untick Is Opened) → **Run Immediately** → New Blank Automation.
Actions:
1. **Choose from Menu** ("Log a Kaspi payment?") with options **Log** and **Skip**
2. Under **Log**: **Open URLs** → https://dimasena.github.io/expense-tracker/
3. Leave **Skip** empty
