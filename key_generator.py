import hashlib
import sys
import os

# विंडोज टर्मिनल में हिंदी अक्षरों को बिल्कुल सही दिखाने के लिए सेटिंग
if sys.platform.startswith('win'):
    os.system('chcp 65001 > nul')

def generate_key_for_user(product_id, months, seq):
    MASTER_SALT = "ADHIWAKTA_SECURE_SALT_2026"
    raw_string = f"{product_id}-{months}-{seq}-{MASTER_SALT}"
    hash_digest = hashlib.sha256(raw_string.encode()).hexdigest().upper()
    return f"KEY-{hash_digest[:5]}-{hash_digest[5:10]}-{hash_digest[10:15]}"

print("=== 🛠️ एडवोकेट सर का एडवांस्ड की-जनरेटर PANEL ===")
user_id = input("यूजर का Product ID दर्ज करें: ").strip()

print("\n--- प्लान विकल्प (Period) ---")
print("1 -> 1 माह  | 2 -> 2 माह  | 3 -> 3 माह")
print("12 -> 1 साल | 24 -> 2 साल | 36 -> 3 साल | 60 -> 5 साल")
choices = [1, 2, 3, 12, 24, 36, 60]

try:
    plan_months = int(input("\nमहीनों की संख्या लिखें (Period): "))
    if plan_months in choices:
        print("\n--- की-सीक्वेंस (Key Sequence) ---")
        print("सामान्यतः पहली बार के लिए '1' दर्ज करें।")
        print("यदि पुरानी चाबी ब्लॉक करके उसी कंप्यूटर के लिए नई चाबी बनानी है, तो '2' दर्ज करें।")
        key_seq = int(input("सीक्वेंस नंबर दर्ज करें (1 से 5): "))
        
        if 1 <= key_seq <= 5:
            generated_key = generate_key_for_user(user_id, plan_months, key_seq)
            print("\n==============================================")
            print(f"तैयार एक्टिवेशन की (Sequence {key_seq} के लिए):")
            print(f"{generated_key}")
            print("==============================================")
        else:
            print("गलत सीक्वेंस नंबर!")
    else:
        print("त्रुटि: गलत महीने चुने गए।")
except ValueError:
    print("त्रुटि: कृपया सही अंक दर्ज करें।")

input("\nबंद करने के लिए एंटर दबाएं...")