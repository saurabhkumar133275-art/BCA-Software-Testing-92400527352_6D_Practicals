# Practical 2: Boundary Value Analysis - Purchase Discount

## Aim

Purchase amount ke minimum, maximum, aur discount slab boundaries par calculator ko test karna. Selenium Chrome mein har input automatic dalega, actual output ko Python ke independently calculated expected output se compare karega, aur Excel report banayega.

## Discount rules

| Purchase amount | Discount |
| --- | ---: |
| ₹0 - ₹999 | 0% |
| ₹1,000 - ₹4,999 | 5% |
| ₹5,000 - ₹9,999 | 10% |
| ₹10,000 - ₹100,000 | 15% |

Valid range ₹0 se ₹100,000 tak hai, dono limits inclusive hain. Is range ke bahar calculator validation error dikhata hai.

## Boundary Value Analysis (BVA) simple Hinglish mein

BVA black-box testing technique hai. Isme input range ki limits aur unke aas-paas ke values test karte hain, kyunki bugs aksar boundary ke paas milte hain. Jaise 1,000 par discount 5% hona chahiye, lekin 999 par 0% aur 1,001 par 5% rehna chahiye.

Is practical mein ₹0 minimum, ₹100,000 maximum, aur ₹1,000, ₹5,000, ₹10,000 discount slab boundaries hain. Har slab ke just-below, exact-boundary, aur just-above inputs test hote hain. `-1` aur `100001` invalid range ko verify karte hain. Is tarah kul 13 test cases hain.

Python `Decimal` se expected discount/payable amount nikalta hai; browser ka result alag se read karke compare hota hai. Match hua to PASS, warna FAIL. Script execution ke baad `test_results.xlsx` mein Practical 1 jaisa heading/metadata, right-side execution summary, test-case table, PASS/FAIL colors, aur conclusion save hote hain. Selenium Manager ChromeDriver ko automatically manage karta hai.

## Files

- `discount.html`: responsive discount calculator
- `test_discount.py`: Selenium automation, independent expected-value calculation, aur Excel report generation
- `requirements.txt`: required Python packages
- `test_results.xlsx`: test chalne ke baad generated execution report

## Run in Windows PowerShell

Project root se commands:

```powershell
cd "D:\BCA_6D\ST\Practical\Boundary Value Analysis – Purchase Discount\Practical2_BVA"
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python test_discount.py
```

Chrome installed hona chahiye aur first run mein Selenium Manager ko driver download/manage karne ke liye internet access chahiye. Chrome window test cases ke dauran khuli rahegi aur script khatam hone par automatically close hogi. `test_results.xlsx` isi folder mein milegi.

## Lab mein explain karne ke liye

1. `discount.html` calculator aur discount slabs define karta hai.
2. `test_discount.py` mein har test case ka input aur scenario diya gaya hai.
3. Har amount ke liye Python `Decimal` se expected result independently calculate hota hai.
4. Selenium WebDriver Chrome kholta hai, amount enter karta hai, button click karta hai, aur explicit wait ke baad result read karta hai.
5. Expected aur actual percentage, discount, final amount, ya validation message compare hote hain.
6. Har test ka PASS/FAIL aur total/passed/failed summary Excel workbook mein likhi jaati hai.

BVA ka fayda yeh hai ki kam test cases mein important limits aur unke paas ke behavior ko systematically check kiya ja sakta hai.
