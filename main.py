"""
نظام ميزان الشاحنات - برنامج سطح مكتب مستقل تماماً
لا يوجد خادم HTTP ولا متصفح - كل شيء عبر pywebview API bridge
مطابق لـ v51 - يستخدم Access (.mdb) أو SQLite أو JSON

طريقة التشغيل على اللابتوب:
  ويندوز: شغّل 2_تشغيل_سريع.bat  (أول مرة: 1_تشغيل_اول_مرة.bat)
  أو: python main.py
"""
import os
import sys
import traceback

# ===== 1. التأكد من تهيئة قاعدة البيانات =====
try:
    import database as db
    db.ensure_tables()
except Exception as e:
    print("[خطأ] فشل تهيئة قاعدة البيانات:", e)
    traceback.print_exc()
    input("اضغط Enter للخروج...")
    sys.exit(1)

# ===== 2. استيراد API =====
try:
    from api import Api
    api_instance = Api()
except Exception as e:
    print("[خطأ] فشل تحميل API:", e)
    traceback.print_exc()
    input("اضغط Enter للخروج...")
    sys.exit(1)


def show_startup_info():
    """معلومات بدء التشغيل في الكونسول"""
    try:
        info = db.get_db_info()
        print("=" * 60)
        print("  نظام ميزان الشاحنات - إبن يحيى للموازين v52")
        print("  برنامج لابتوب مستقل (بدون متصفح، بدون خادم)")
        print("=" * 60)
        print(f"  وضع قاعدة البيانات : {info.get('mode', 'غير معروف')}")
        print(f"  ملف Access         : {info.get('mdb', {}).get('exists', False)}")
        if info.get('mdb', {}).get('exists'):
            print(f"  حجم MDB            : {info.get('mdb', {}).get('size_h', '-')}")
        print(f"  ملف SQLite         : {info.get('sqlite', {}).get('exists', False)}")
        print(f"  الدخول             : admin / 1234")
        print("=" * 60)
        print("  النافذة ستفتح خلال لحظات...")
        print("=" * 60)
    except Exception as e:
        print("[تنبيه] تعذر عرض معلومات البدء:", e)


def check_webview_runtime():
    """فحص وجود Edge WebView2 على ويندوز"""
    if os.name != 'nt':
        return True, ""
    # ويندوز - فحص WebView2
    try:
        import winreg
        # مفاتيح التسجيل التي تدل على وجود WebView2
        keys_to_check = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A5E8C5}"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A5E8C5}"),
            (winreg.HKEY_CURRENT_USER, r"Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A5E8C5}"),
        ]
        for hive, path in keys_to_check:
            try:
                with winreg.OpenKey(hive, path) as key:
                    val, _ = winreg.QueryValueEx(key, "pv")
                    if val and val != "0.0.0.0":
                        return True, val
            except:
                continue
        return False, "غير مثبت"
    except Exception:
        return True, ""  # لا نعرف، نتركها تجرب


def main():
    """تشغيل التطبيق كبرنامج سطح مكتب مستقل"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    html_path = os.path.join(base_dir, 'templates', 'index.html')

    # التحقق من ملف HTML
    if not os.path.exists(html_path):
        print(f"[خطأ] ملف الواجهة غير موجود: {html_path}")
        input("اضغط Enter للخروج...")
        sys.exit(1)

    print(f"[معلومات] مسار البرنامج: {base_dir}")
    print(f"[معلومات] ملف الواجهة: {html_path}")

    # فحص WebView2 على ويندوز
    if os.name == 'nt':
        wv_ok, wv_ver = check_webview_runtime()
        if not wv_ok:
            print()
            print("=" * 60)
            print("  [تنبيه] Microsoft Edge WebView2 غير مثبت!")
            print("  pywebview يحتاجه على ويندوز لفتح النافذة.")
            print("  تحميله من:")
            print("  https://developer.microsoft.com/microsoft-edge/webview2/")
            print("=" * 60)
            ans = input("هل تريد المحاولة على أي حال؟ (y/n): ").strip().lower()
            if ans != 'y':
                sys.exit(1)
        else:
            print(f"[معلومات] Edge WebView2: {wv_ver}")

    # استيراد pywebview
    try:
        import webview
        print(f"[معلومات] pywebview الإصدار: {getattr(webview, '__version__', 'غير معروف')}")
    except ImportError:
        print("[خطأ] pywebview غير مثبت!")
        print("شغّل: pip install pywebview")
        input("اضغط Enter للخروج...")
        sys.exit(1)

    # إنشاء النافذة — بدون أيقونة في البداية لتجنب مشاكل التحميل
    print("[معلومات] جاري إنشاء النافذة...")
    try:
        webview.create_window(
            title='نظام ميزان الشاحنات - إبن يحيى للموازين v52',
            url=html_path,
            js_api=api_instance,
            width=1280,
            height=800,
            min_size=(1024, 600),
            text_select=False,
            confirm_close=False,
        )
    except Exception as e:
        print(f"[خطأ] فشل إنشاء النافذة: {e}")
        traceback.print_exc()
        input("اضغط Enter للخروج...")
        sys.exit(1)

    # تشغيل النافذة - بدون أيقونة في البداية لتجنب مشايل System.Drawing.Icon
    print("[معلومات] جاري تشغيل النافذة...")
    try:
        webview.start(debug=False)
        print("[معلومات] تم إغلاق النافذة بشكل طبيعي")
    except Exception as e:
        print(f"[خطأ] فشل تشغيل الواجهة: {e}")
        traceback.print_exc()
        print()
        print("أسباب محتملة:")
        print("1. Microsoft Edge WebView2 غير مثبت (ويندوز 7/8)")
        print("   تحميل: https://developer.microsoft.com/microsoft-edge/webview2/")
        print("2. تعارض مع مكتبة pywebview - حدّث: pip install --upgrade pywebview")
        print("3. مشكلة في كرت الشاشة - جرب: set WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=--disable-gpu")
        input("\nاضغط Enter للخروج...")
        sys.exit(1)


if __name__ == '__main__':
    show_startup_info()
    try:
        main()
    except KeyboardInterrupt:
        print("\n[تم الإيقاف بواسطة المستخدم]")
    except Exception as e:
        print(f"\n[خطأ غير متوقع]: {e}")
        traceback.print_exc()
        input("\nاضغط Enter للخروج...")
