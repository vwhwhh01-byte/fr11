import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import csv, threading, time, re, random, traceback, json, unicodedata
from urllib.parse import urlsplit, unquote, parse_qsl
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
from auto_data_generator import AlgerianDataGenerator


class RowPreSubmitError(RuntimeError):
    """A row is incomplete or invalid before any final-order click."""


ALIASES = {
    "name": ["name", "full name", "fullname", "customer name", "nom", "nom complet", "prenom et nom",
             "الاسم", "الاسم الكامل", "اسم الزبون", "الاسم و اللقب", "اللقب والاسم"],
    "phone": ["phone", "telephone", "tel", "mobile", "phone number", "numero telephone",
              "رقم الهاتف", "الهاتف", "التليفون", "رقم الجوال", "رقم الموبايل"],
    "email": ["email", "e-mail", "courriel", "البريد الالكتروني", "البريد الإلكتروني"],
    "address": ["address", "street", "full address", "adresse", "adresse complete",
                "العنوان", "عنوان", "العنوان الكامل"],
    "wilaya": ["wilaya", "state", "province", "region", "ولاية", "الولاية"],
    "commune": ["commune", "city", "town", "municipality", "بلدية", "البلدية", "المدينة"],
    "delivery": ["delivery", "shipping", "shipping method", "livraison", "mode de livraison", "التوصيل", "طريقة التوصيل", "التوصيل للمنزل"],
}
ORDER_WORDS = ["order now", "place order", "confirm order", "submit order", "complete order", "complete purchase",
               "pay now", "place your order", "commander", "valider la commande", "confirmer la commande", "passer commande",
               "finaliser la commande", "payer maintenant", "اطلب الآن", "اطلب الان", "اطلبه الآن", "اطلبه الان", "إطلب الآن", "إطلب الان", "تأكيد الطلب", "تأكيد", "أكمل الطلب",
               "إتمام الطلب", "إتمام الشراء", "دفع الآن", "ثبت الطلب", "اشتري الآن", "اشتري الان", "إشتري الآن", "إشتري الان", "شراء الآن", "شراء الان", "إشتري الان - الدفع عند الإستلام", "إشتري الآن - الدفع عند الاستلام"]
PRODUCT_ORDER_NOW_WORDS = [
    "order now", "iorder now", "buy it now", "buy now", "buy", "purchase now", "purchase",
    "commander maintenant", "commander", "passer commande", "acheter maintenant", "acheter",
    "اشتر الآن", "اشتر الان", "اشتري الآن", "اشتري الان", "شراء الآن", "شراء",
    "اطلب الآن", "اطلب الان", "اطلب", "طلب الآن", "إطلب الآن", "إطلب الان", "طلب"
]

ADD_WORDS = ["add to cart", "add to bag", "buy now", "add", "ajouter au panier", "acheter maintenant",
             "أضف إلى السلة", "اضف الى السلة", "اشتر الآن", "اشتري الآن", "أطلب الآن"]
CHECKOUT_WORDS = ["checkout", "proceed to checkout", "go to checkout", "view cart", "cart",
                  "passer à la caisse", "commander", "voir le panier", "السلة", "إتمام الطلب",
                  "إكمال الطلب", "الدفع", "متابعة الطلب"]
VARIANT_WORDS = ["variant", "size", "color", "colour", "option", "taille", "couleur",
                 "المقاس", "القياس", "اللون", "النوع", "الخيار", "الحجم"]

SUCCESS_WORDS = ["thank you", "order received", "order confirmed", "thank you for your order",
                 "تم استلام طلبك", "تم تأكيد طلبك", "شكرا لطلبك", "نجاح الطلب"]

def norm(s):
    normalized = unicodedata.normalize("NFKD", str(s or "").lower())
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9\u0600-\u06ff]+", " ", normalized).strip()

def norm_loose(s):
    """Normalize Arabic/Latin labels for dropdown matching."""
    t = norm(s)
    # Common Arabic spelling variants seen in checkout lists.
    t = t.replace("ى", "ي").replace("ة", "ه").replace("ـ", "")
    return re.sub(r"\s+", " ", t).strip()


def _option_pieces(text):
    """Split labels such as '04 - Oum El Bouaghi - أم البواقي'."""
    raw = str(text or "")
    parts = [p.strip() for p in re.split(r"\s*[-–—|/]\s*", raw) if p.strip()]
    return [norm_loose(p) for p in parts if not re.fullmatch(r"\d{1,3}", p)]


def match_option(opts, latin="", arabic="", code="", numeric_id=""):
    """Match the rendered option using the language actually present in the list."""
    latin_n, arabic_n = norm_loose(latin), norm_loose(arabic)
    code_n, id_n = norm_loose(code), norm_loose(numeric_id)
    best = None
    best_score = -1

    for o in opts:
        text = str(o.get("text", ""))
        value = str(o.get("value", ""))
        pieces = _option_pieces(text)
        whole = norm_loose(text)
        candidates = [x for x in (latin_n, arabic_n) if x]
        score = 0

        # Exact whole-label / exact component matches are strongest.
        if whole in candidates:
            score = 100
        elif any(c and c in pieces for c in candidates):
            score = 95
        elif any(c and (c in whole or whole in c) for c in candidates):
            score = 80

        # Codes/IDs are useful when the site exposes them in value or label.
        if code_n and (code_n == norm_loose(value) or code_n in pieces or re.search(r"(?<!\d)" + re.escape(code_n) + r"(?!\d)", whole)):
            score = max(score, 90)
        if id_n and (id_n == norm_loose(value) or id_n in pieces):
            score = max(score, 88)

        if score > best_score:
            best_score, best = score, o

    return (best, "language-aware match") if best_score >= 80 else (None, "")


# Arabic Wilaya names are converted to the French names commonly shown by
# Algerian checkout dropdowns. Numeric Wilaya codes are deliberately not used.
WILAYA_AR_TO_FR = {
    "أدرار":"Adrar", "الشلف":"Chlef", "الأغواط":"Laghouat", "أم البواقي":"Oum El Bouaghi",
    "باتنة":"Batna", "بجاية":"Bejaia", "بسكرة":"Biskra", "بشار":"Bechar",
    "البليدة":"Blida", "البويرة":"Bouira", "تمنراست":"Tamanrasset", "تبسة":"Tebessa",
    "تلمسان":"Tlemcen", "تيارت":"Tiaret", "تيزي وزو":"Tizi Ouzou", "الجزائر":"Alger",
    "الجلفة":"Djelfa", "جيجل":"Jijel", "سطيف":"Setif", "سعيدة":"Saida",
    "سكيكدة":"Skikda", "سيدي بلعباس":"Sidi Bel Abbes", "عنابة":"Annaba",
    "قالمة":"Guelma", "قسنطينة":"Constantine", "المدية":"Medea", "مستغانم":"Mostaganem",
    "المسيلة":"M'Sila", "معسكر":"Mascara", "ورقلة":"Ouargla", "وهران":"Oran",
    "البيض":"El Bayadh", "إليزي":"Illizi", "برج بوعريريج":"Bordj Bou Arreridj",
    "بومرداس":"Boumerdes", "الطارف":"El Tarf", "تندوف":"Tindouf", "تيسمسيلت":"Tissemsilt",
    "الوادي":"El Oued", "خنشلة":"Khenchela", "سوق أهراس":"Souk Ahras",
    "تيبازة":"Tipaza", "ميلة":"Mila", "عين الدفلى":"Ain Defla", "النعامة":"Naama",
    "عين تموشنت":"Ain Temouchent", "غرداية":"Ghardaia", "غليزان":"Relizane",
    "تيميمون":"Timimoun", "برج باجي مختار":"Bordj Badji Mokhtar", "أولاد جلال":"Ouled Djellal",
    "بني عباس":"Beni Abbes", "عين صالح":"In Salah", "عين قزام":"In Guezzam",
    "تقرت":"Touggourt", "جانت":"Djanet", "المغير":"El Meghaier", "المنيعة":"El Meniaa"
}


# Commune Arabic -> French names.  The mapping is loaded once from a public
# bilingual Algeria commune dataset when an Arabic commune is encountered.
# French input is kept unchanged.  No numeric commune codes are used.
COMMUNE_AR_TO_FR = {}
_COMMUNE_MAP_LOADED = False
_COMMUNE_MAP_URL = (
    "https://raw.githubusercontent.com/el-amin-dev/algeria-wilayas-communes/"
    "main/data/communes.json"
)

def _load_commune_ar_to_fr():
    global _COMMUNE_MAP_LOADED, COMMUNE_AR_TO_FR
    if _COMMUNE_MAP_LOADED:
        return bool(COMMUNE_AR_TO_FR)
    _COMMUNE_MAP_LOADED = True
    # Optional local cache allows the app to work without re-downloading after
    # the first successful load.
    cache_path = Path(__file__).with_name("communes_ar_fr.json")
    try:
        if cache_path.exists():
            data = json.loads(cache_path.read_text(encoding="utf-8"))
        else:
            from urllib.request import urlopen, Request
            req = Request(_COMMUNE_MAP_URL, headers={"User-Agent": "Auto-Order-Tester/19.5"})
            with urlopen(req, timeout=8) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            try:
                cache_path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            except Exception:
                pass
        rows = data.get("communes", []) if isinstance(data, dict) else data
        for item in rows:
            ar = str(item.get("nom_ar", "") or "").strip()
            fr = str(item.get("nom_fr", "") or "").strip()
            if ar and fr:
                COMMUNE_AR_TO_FR[norm(ar)] = fr
        return bool(COMMUNE_AR_TO_FR)
    except Exception:
        return False

def commune_french_name(value):
    raw = str(value or "").strip()
    if not raw:
        return raw
    # Already-Latin/French values are preserved exactly.
    if not re.search(r"[\u0600-\u06ff]", raw):
        return raw
    if _load_commune_ar_to_fr():
        mapped = COMMUNE_AR_TO_FR.get(norm(raw))
        if mapped:
            return mapped
    return ""

def wilaya_french_name(value):
    raw = str(value or '').strip()
    n = norm(raw)
    n = re.sub(r'^(ولاية|الولاية)\s+', '', n).strip()
    for ar, fr in WILAYA_AR_TO_FR.items():
        if norm(ar) == n or norm(ar) in n:
            return fr
    return raw


def parse_proxy_entry(value):
    """Convert one user-supplied proxy URL into Playwright's proxy options."""
    raw = str(value or '').strip()
    if not raw:
        return None
    if '://' not in raw:
        raw = 'http://' + raw
    parts = urlsplit(raw)
    if parts.scheme.lower() not in ('http', 'https', 'socks5') or not parts.hostname or not parts.port:
        raise ValueError('Unsupported proxy. Use http://host:port, authenticated http(s)://user:pass@host:port, or socks5://host:port.')
    result = {'server': f'{parts.scheme.lower()}://{parts.hostname}:{parts.port}'}
    if parts.username is not None:
        result['username'] = unquote(parts.username)
    if parts.password is not None:
        result['password'] = unquote(parts.password)
    return result


def load_rows(path):
    p = Path(path)
    if p.suffix.lower() == ".csv":
        with p.open("r", encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    vals = list(ws.iter_rows(values_only=True))
    if not vals:
        return []
    headers = [str(x or "").strip() for x in vals[0]]
    return [dict(zip(headers, row)) for row in vals[1:] if any(x is not None for x in row)]

def canonical(row):
    out = {}
    for k, v in row.items():
        nk = norm(k)
        for target, names in ALIASES.items():
            if nk in [norm(x) for x in names]:
                value = "" if v is None else str(v).strip()
                # Excel may store Algerian mobile numbers as numeric cells and drop
                # the leading zero. Restore it when the value is exactly 9 digits.
                if target == "phone":
                    digits = re.sub(r"\D", "", value)
                    if len(digits) == 9:
                        value = "0" + digits
                out[target] = value
    return out

class Tester:
    def __init__(self, root):
        self.root = root
        root.title("Auto Order Tester — Adaptive Checkout QA v19.6.19")
        root.geometry("980x780")
        root.minsize(850, 650)
        self.rows, self.running, self.stop_flag = [], False, False
        self.run_rows = []
        self.data_mode = tk.StringVar(value="excel")
        self.report = []
        self._ui()

    def _ui(self):
        m = ttk.Frame(self.root, padding=12); m.pack(fill="both", expand=True)
        ttk.Label(m, text="AUTO ORDER TESTER", font=("Segoe UI", 19, "bold")).pack(anchor="w")
        ttk.Label(m, text="Automated checkout QA for stores you own or are authorized to test",
                  foreground="#555").pack(anchor="w", pady=(0, 10))

        f = ttk.LabelFrame(m, text="1. Store URL"); f.pack(fill="x", pady=5)
        self.url = tk.StringVar()
        ttk.Entry(f, textvariable=self.url).pack(side="left", fill="x", expand=True, padx=8, pady=8)
        ttk.Label(f, text="URL may be a product page or checkout page").pack(side="right", padx=8)

        f = ttk.LabelFrame(m, text="2. Customer data source"); f.pack(fill="x", pady=5)
        mode_row = ttk.Frame(f); mode_row.pack(fill="x", padx=8, pady=(7, 2))
        ttk.Radiobutton(mode_row, text="Mode 1 — Excel / CSV", variable=self.data_mode,
                        value="excel").pack(side="left", padx=(0, 18))
        ttk.Radiobutton(mode_row, text="Mode 2 — Auto Generate (reference datasets)",
                        variable=self.data_mode, value="auto").pack(side="left")
        ttk.Label(f, text="Auto Generate uses the bundled Algerian names, surnames and commune/Wilaya datasets. Excel data is never modified.",
                  foreground="#555", wraplength=900).pack(anchor="w", padx=8, pady=(2, 5))
        excel_frame = ttk.LabelFrame(f, text="Excel / CSV file (used only in Excel mode)"); excel_frame.pack(fill="x", padx=6, pady=(0, 6))
        self.file_label = tk.StringVar(value="No data file loaded")
        ttk.Label(excel_frame, textvariable=self.file_label).pack(side="left", padx=8, pady=8)
        ttk.Button(excel_frame, text="Load file", command=self.load).pack(side="right", padx=8)

        f = ttk.LabelFrame(m, text="3. Run settings"); f.pack(fill="x", pady=5)
        r = ttk.Frame(f); r.pack(fill="x", padx=8, pady=7)
        ttk.Label(r, text="Maximum orders this run:").pack(side="left")
        self.max_orders = tk.IntVar(value=1)
        ttk.Spinbox(r, from_=1, to=1000, width=6, textvariable=self.max_orders).pack(side="left", padx=6)
        ttk.Label(r, text="Delay after successful order (seconds):").pack(side="left", padx=(20, 0))
        self.delay = tk.IntVar(value=15)
        ttk.Spinbox(r, from_=0, to=3600, increment=1, width=7, textvariable=self.delay).pack(side="left", padx=6)
        self.random_rows = tk.BooleanVar(value=False)
        ttk.Checkbutton(r, text="Randomize data-row order", variable=self.random_rows).pack(side="left", padx=14)
        self.headless = tk.BooleanVar(value=False)
        ttk.Checkbutton(r, text="Run hidden in background (Headless) — leave OFF for normal browser behavior", variable=self.headless).pack(side="left", padx=14)

        proxy_frame = ttk.LabelFrame(f, text="Optional proxy pool — one proxy per line (rotates by row)")
        proxy_frame.pack(fill="x", padx=8, pady=(0, 8))
        self.proxy_text = tk.Text(proxy_frame, height=3, wrap="none")
        self.proxy_text.pack(fill="x", padx=6, pady=6)
        ttk.Label(proxy_frame, text="Examples: http://host:port | http://user:pass@host:port | socks5://host:port. Empty = normal connection. You provide the proxies; the app does not obtain IPs.",
                  foreground="#555", wraplength=900, justify="left").pack(anchor="w", padx=6, pady=(0, 6))

        self.authorized = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, variable=self.authorized,
            text="I own / am authorized to test this store, use synthetic data, and have prevented test orders from being fulfilled or contacted."
        ).pack(anchor="w", padx=8, pady=(0, 8))

        actions = ttk.Frame(m); actions.pack(fill="x", pady=8)
        self.start_btn = ttk.Button(actions, text="START AUTOMATIC TEST", command=self.start)
        self.start_btn.pack(side="left", padx=4)
        self.stop_btn = ttk.Button(actions, text="STOP", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=4)
        ttk.Button(actions, text="Save CSV report", command=self.save).pack(side="left", padx=4)

        ttk.Label(m, text="Activity / results", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        self.log = tk.Text(m, height=23, wrap="word", state="disabled")
        self.log.pack(fill="both", expand=True, pady=5)
        ttk.Label(m, text=("Compatibility note: each store's checkout is different. The engine discovers common "
                            "Arabic/French/English field and button patterns at runtime and does not use an Add to Cart flow. "
                            "Headed and Headless use the same checkout actions and pacing. It does not bypass CAPTCHA, "
                            "login, bot checks, or rate limits. Orders are submitted sequentially, not concurrently. "
                            "Native dependent Wilaya/Commune dropdowns are supported; custom JavaScript widgets are handled "
                            "when their accessible controls/options are exposed."),
                  foreground="#8a3b12", wraplength=930, justify="left").pack(anchor="w", pady=4)
        ttk.Label(m, text=("Retry policy: recoverable failures before final submit retry the SAME row with 0s delay. "
                            "The chosen delay applies only after confirmed success. Invalid row data is skipped; "
                            "an unconfirmed submit is never repeated automatically; server 401/403/429 responses stop the batch. "
                            "Duplicate Excel rows and duplicate generated phone numbers are filtered."),
                  foreground="#345b3a", wraplength=930, justify="left").pack(anchor="w", pady=(0, 5))
        self.write("Ready: v19.6.19 — same-row safe retries, unique-row filtering, success-only delay and lifecycle diagnostics.")
        self.write("Auto Generate reproduces the reference datasets and selection rules; generated rows are kept separately from imported Excel rows.")

    def write(self, msg):
        self.root.after(0, self._write_ui, f"[{time.strftime('%H:%M:%S')}] {msg}")
    def _write_ui(self, msg):
        self.log.configure(state="normal"); self.log.insert("end", msg + "\n")
        self.log.see("end"); self.log.configure(state="disabled")

    def load(self):
        p = filedialog.askopenfilename(filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv")])
        if not p: return
        try:
            self.rows = [canonical(x) for x in load_rows(p)]
            self.rows = [x for x in self.rows if any(x.values())]
            if not self.rows: raise ValueError("No usable rows. Check the header row.")
            self.file_label.set(f"{Path(p).name} — {len(self.rows)} rows")
            self.write(f"Loaded {len(self.rows)} rows.")
        except Exception as e: messagebox.showerror("Import error", str(e))

    def stop(self):
        self.stop_flag = True
        self.write("Stop requested. Current page will be stopped at the next safe checkpoint.")

    def start(self):
        if self.running: return
        url = self.url.get().strip()
        if not url.startswith(("https://", "http://")):
            messagebox.showwarning("URL", "Enter a full http:// or https:// URL."); return
        mode = self.data_mode.get()
        if mode == "excel" and not self.rows:
            messagebox.showwarning("Data", "Load an Excel/CSV file first, or select Auto Generate mode."); return
        if not self.authorized.get():
            messagebox.showwarning("Authorization required",
                "Confirm that this is your store / an authorized test store and that test orders cannot be fulfilled or contacted."); return
        n = max(1, min(1000, int(self.max_orders.get())))
        if mode == "excel":
            if n > len(self.rows):
                messagebox.showwarning("Not enough rows", f"You requested {n} orders but only {len(self.rows)} data rows exist."); return
            unique_rows = []
            seen_keys = set()
            duplicate_row_numbers = []
            for source_row_number, source_row in enumerate(self.rows, 1):
                normalized = canonical(source_row)
                phone_key = norm_loose(normalized.get("phone", ""))
                full_key = tuple(sorted((k, norm_loose(v)) for k, v in normalized.items() if str(v or "").strip()))
                identity_key = ("phone", phone_key) if phone_key else ("row", full_key)
                if identity_key in seen_keys:
                    duplicate_row_numbers.append(source_row_number)
                    continue
                seen_keys.add(identity_key)
                unique_rows.append(source_row)
            self.run_rows = unique_rows
            if duplicate_row_numbers:
                self.write("Duplicate source rows excluded before the run: " + ", ".join(map(str, duplicate_row_numbers[:40])))
            if not self.run_rows:
                messagebox.showwarning("No unique rows", "All loaded rows were duplicates or empty.")
                return
            if n > len(self.run_rows):
                n = len(self.run_rows)
                self.max_orders.set(n)
                self.write(f"Maximum run size reduced to {n}: only unique Excel/CSV rows are available.")
            mode_label = "Excel / CSV (duplicates removed)"
        else:
            try:
                self.run_rows = AlgerianDataGenerator().generate_rows(n, detailed=True)
            except Exception as e:
                messagebox.showerror("Auto Generate", f"Could not load generator datasets: {e}"); return
            mode_label = "Auto Generate"
            self.write(f"Generated {len(self.run_rows)} local synthetic rows from bundled reference datasets.")
        if not messagebox.askyesno("Confirm authorized test submission",
            f"Mode: {mode_label}\nThis will attempt up to {n} test checkout submission(s) sequentially to:\n{url}\n\n"
            "Continue only on a store you own or are authorized to test, with fulfillment and customer contact disabled."):
            self.run_rows = []
            return
        raw_proxies = self.proxy_text.get("1.0", "end").splitlines()
        try:
            self.proxy_pool = [parse_proxy_entry(x) for x in raw_proxies if x.strip()]
        except Exception as e:
            messagebox.showwarning("Proxy pool", str(e)); return
        self.running, self.stop_flag = True, False
        self.start_btn.configure(state="disabled"); self.stop_btn.configure(state="normal")
        threading.Thread(target=self.run_batch, daemon=True).start()

    def _run_row_attempt(self, browser, row, row_number, proxy_config, attempt_number):
        """Run one attempt for a logical data row.

        Only failures that are known to happen before the final submit are safe for
        automatic retry. A dispatched submit with no definitive answer is kept
        unconfirmed to avoid accidentally creating a duplicate order.
        """
        context = None
        page = None
        result = "not submitted"
        submit_attempted = False
        state = "retryable"

        try:
            context_options = {"viewport": {"width": 1365, "height": 900}}
            if proxy_config:
                context_options["proxy"] = proxy_config
            context = browser.new_context(**context_options)
            page = context.new_page()
            self._attach_page_lifecycle_monitor(context, page, f"row {row_number}, attempt {attempt_number}")
            requested_store_url = self.url.get().strip()
            page = self._open_store(page, requested_store_url)
            self._assert_main_page_usable(page, "after opening the store")
            page.wait_for_timeout(700)
            navigation_guard = getattr(page, "_aot_precheckout_guard", None)
            if navigation_guard is None:
                navigation_guard = self._install_pre_checkout_navigation_guard(page, requested_store_url)

            bootstrap_events = []
            self._install_submission_network_monitor(page, bootstrap_events)
            if not self._has_customer_fields(page):
                clicked_order_cta = self._try_product_order_cta(page)
                if clicked_order_cta:
                    self._assert_main_page_usable(page, "after the product Order Now CTA")
                    self.write("Clicked product Order Now CTA; waiting for checkout form to stabilize.")
                    if not self._wait_for_checkout_stability(page, timeout=12000):
                        raise RowPreSubmitError("Direct-order CTA was clicked but the customer checkout did not stabilize.")
                elif not self._has_customer_fields(page):
                    raise RowPreSubmitError("Direct Order Now CTA was not found; no final order click was attempted.")

            filled = self._fill(page, row)
            self._assert_main_page_usable(page, "after filling checkout fields")
            self.write(f"Detected and filled {filled} field(s).")
            self._validate_row_before_submit(page, row)

            checkout_bootstrap = [e for e in bootstrap_events if any(
                token in e.get("url", "").lower()
                for token in ("checkout", "order", "commande")
            )]
            if checkout_bootstrap:
                self.write("Checkout bootstrap requests observed: " + "; ".join(
                    f"{e.get('method')} {e.get('url')} [{e.get('status', 'request')}]"
                    for e in checkout_bootstrap[-6:]
                ))
            else:
                self.write("No checkout/order bootstrap request was observed before submit.")
            self._log_session_network_events(bootstrap_events, "before submit")
            self._log_session_state(page, "before submit")
            self._log_checkout_form_metadata(page, "before submit")

            if self.stop_flag:
                self._remove_pre_checkout_navigation_guard(page, navigation_guard)
                result = "stopped before submit by user"
                state = "stopped"
            else:
                network_events = []
                self._install_submission_network_monitor(page, network_events)
                self.write("Pre-submit document freeze remains active until the verified final button is dispatched.")
                self._assert_main_page_usable(page, "immediately before final order submit")
                clicked = self._submit(page)
                submit_attempted = bool(getattr(page, "_aot_submit_attempted", clicked))
                if clicked:
                    result, evidence = self._verify_order_creation(page, network_events)
                    self.write("Order verification: " + evidence)
                    if result.startswith("order creation evidence detected"):
                        state = "confirmed"
                        try:
                            if not page.is_closed():
                                self.write("Order confirmed; keeping the confirmation page visible for 3 seconds.")
                                page.wait_for_timeout(3000)
                                self.write("Confirmation-page 3-second hold completed.")
                        except Exception as hold_error:
                            self.write("Confirmation-page hold ended early: " + str(hold_error)[:140])
                    elif result.startswith("submit rejected by server"):
                        state = "server_rejected"
                        self.write("The server explicitly rejected this submit. Automatic retries are disabled for server access/rate-limit responses.")
                    else:
                        state = "unconfirmed"
                        self.write("Submit was dispatched but no definitive confirmation was found. This result is unconfirmed; it will not be retried to avoid a duplicate order.")
                else:
                    submit_attempted = bool(getattr(page, "_aot_submit_attempted", False))
                    result = "submit not dispatched; row failed before final submit"
                    state = "retryable" if not submit_attempted else "unconfirmed"

        except RowPreSubmitError as e:
            result = "skipped before submit: " + str(e)[:220]
            # Missing/invalid supplied values or absent matching location options
            # will not improve by repeating the same row. Other checkout-stability
            # failures may be transient and can be retried with the same data.
            message = str(e).lower()
            if "required checkout data not verified" in message or "no matching rendered option" in message:
                state = "permanent"
                self.write(f"Row {row_number}: {result}. Data is not valid for this rendered checkout; this row will not be submitted.")
            elif self.stop_flag:
                state = "stopped"
                self.write(f"Row {row_number}: stopped by user before final submit.")
            else:
                state = "retryable"
                self.write(f"Row {row_number}: {result}. Safe pre-submit failure; the same row will be retried immediately.")
        except Exception as e:
            result = "row error: " + str(e)[:220]
            submit_attempted = submit_attempted or bool(getattr(page, "_aot_submit_attempted", False)) if page else submit_attempted
            self.write(f"Row {row_number}, attempt {attempt_number}: {result}.")
            if submit_attempted:
                state = "unconfirmed"
                self.write("A final submit may have reached the server; this attempt will not be repeated automatically.")
            elif self.stop_flag:
                state = "stopped"
            else:
                state = "retryable"
                self.write("Failure occurred before final submit; the same row is safe to retry with zero delay.")
        finally:
            if page is not None:
                try:
                    self._log_page_lifecycle_summary(page, f"row {row_number}, attempt {attempt_number} end")
                except Exception:
                    pass
            if context is not None:
                try:
                    context.close()
                except Exception as close_error:
                    self.write(f"Row {row_number}, attempt {attempt_number}: browser context cleanup warning: {str(close_error)[:120]}")

        if submit_attempted and state == "retryable":
            # The side-effect boundary was crossed; never repeat this attempt.
            state = "unconfirmed"
        return {"result": result, "submit_attempted": submit_attempted, "state": state}

    def run_batch(self):
        try:
            indices = list(range(len(self.run_rows)))
            if self.random_rows.get():
                random.shuffle(indices)
            indices = indices[:max(1, min(1000, int(self.max_orders.get())))]
            with sync_playwright() as p:
                browser = p.chromium.launch(
                    headless=bool(self.headless.get()),
                    slow_mo=80
                )
                self.write("Browser mode: " + ("Headless (same checkout workflow/timing as headed)." if self.headless.get() else "Headed (visible browser)."))
                confirmed_count = 0
                failed_count = 0
                uncertain_count = 0
                stopped_count = 0
                total_attempts = 0
                halt_batch = False

                for seq, idx in enumerate(indices, 1):
                    if self.stop_flag or halt_batch:
                        break
                    row = self.run_rows[idx]
                    row_number = idx + 1
                    proxy_config = self.proxy_pool[(seq - 1) % len(self.proxy_pool)] if self.proxy_pool else None
                    if proxy_config:
                        self.write(f"Row {row_number}: using configured test-network route (pool slot {(seq - 1) % len(self.proxy_pool) + 1}).")
                    else:
                        self.write(f"Row {row_number}: using normal network connection (no proxy configured).")

                    attempt_number = 0
                    final_state = "stopped"
                    while not self.stop_flag:
                        attempt_number += 1
                        total_attempts += 1
                        self.write(f"Test {seq}/{len(indices)}: row {row_number}, attempt {attempt_number}.")
                        outcome = self._run_row_attempt(browser, row, row_number, proxy_config, attempt_number)
                        result = outcome["result"]
                        final_state = outcome["state"]
                        self.report.append({
                            "time": time.strftime("%Y-%m-%d %H:%M:%S"),
                            "url": self.url.get(),
                            "data_row": row_number,
                            "attempt": attempt_number,
                            "result": result,
                            "state": final_state,
                        })

                        if final_state == "confirmed":
                            confirmed_count += 1
                            self.write(f"Row {row_number}: CONFIRMED on attempt {attempt_number}.")
                            break
                        if final_state == "retryable":
                            self.write(f"Row {row_number}: recoverable failure on attempt {attempt_number}; retrying the SAME row immediately (0s delay).")
                            continue
                        if final_state == "permanent":
                            failed_count += 1
                            self.write(f"Row {row_number}: FAILED/SKIPPED because its input data does not match the checkout. Moving to the next unique row.")
                            break
                        if final_state == "server_rejected":
                            failed_count += 1
                            halt_batch = True
                            self.write(f"Row {row_number}: server rejected the request. Batch stopped to respect server access controls / rate limits; no automatic retry.")
                            break
                        if final_state == "unconfirmed":
                            uncertain_count += 1
                            self.write(f"Row {row_number}: UNCONFIRMED after submit. Not retrying this row because the server may already have created it; moving to the next unique row.")
                            break
                        if final_state == "stopped":
                            stopped_count += 1
                            self.write(f"Row {row_number}: stopped by user.")
                            break
                        failed_count += 1
                        self.write(f"Row {row_number}: ended with state {final_state}; moving to next row.")
                        break

                    if self.stop_flag:
                        break
                    if halt_batch:
                        break

                    # The configured delay applies ONLY after a confirmed success.
                    # Safe retries and failed/skipped rows use zero seconds.
                    if final_state == "confirmed" and seq < len(indices) and not self.stop_flag:
                        delay = max(0, min(3600, int(self.delay.get())))
                        self.write(f"Row {row_number} succeeded. Proceeding to row {indices[seq] + 1} after configured success delay: {delay}s.")
                        for _ in range(delay):
                            if self.stop_flag:
                                break
                            time.sleep(1)
                    elif seq < len(indices) and not self.stop_flag:
                        self.write(f"Row {row_number} did not confirm success; no success delay applied before row {indices[seq] + 1}.")

                try:
                    browser.close()
                except Exception:
                    pass
                self.write(
                    f"Batch summary: confirmed={confirmed_count}; failed/skipped={failed_count}; "
                    f"submit-unconfirmed={uncertain_count}; stopped={stopped_count}; attempts={total_attempts}; "
                    f"unique-rows-processed={confirmed_count + failed_count + uncertain_count + stopped_count}."
                )
        except Exception as e:
            self.write("Run failed (batch-level): " + str(e))
            self.write(traceback.format_exc())
        finally:
            self.running = False
            self.root.after(0, lambda: self.start_btn.configure(state="normal"))
            self.root.after(0, lambda: self.stop_btn.configure(state="disabled"))
            self.write("Run finished.")

    def _click_text_candidate(self, page, words, timeout=3500):
        # Inspect visible buttons/links by rendered text, accessible name and value.
        try:
            candidates = page.locator("button:visible, a:visible, [role=button]:visible, input[type=button]:visible, input[type=submit]:visible")
            for i in range(min(candidates.count(), 100)):
                el = candidates.nth(i)
                try:
                    info = el.evaluate("""e => ({
                        text: (e.innerText || e.textContent || '').trim(),
                        aria: e.getAttribute('aria-label') || '',
                        title: e.getAttribute('title') || '',
                        value: e.value || '',
                        disabled: !!e.disabled
                    })""")
                    label = norm(" ".join([info["text"], info["aria"], info["title"], info["value"]]))
                    if info["disabled"]:
                        continue
                    if any(norm(w) in label for w in words):
                        el.click(timeout=timeout)
                        page.wait_for_timeout(900)
                        return True
                except Exception:
                    continue
        except Exception:
            pass
        return False

    def _try_product_order_cta(self, page):
        """Adaptive direct-order CTA discovery.

        The engine does not require a fixed "Order Now" selector.  It inventories
        visible controls and scores semantic signals (rendered text, aria/title,
        id/name/class, button role/type, and product-page context).  Cart controls
        are explicitly excluded.  This keeps one method usable across different
        builders while preserving the Direct-Order-only policy.
        """
        if self._has_customer_fields(page):
            return False

        self._page_inventory(page, 'product page')
        candidates = page.locator(
            'button:visible, a:visible, [role=button]:visible, input[type=submit]:visible, '
            'input[type=button]:visible, [onclick]:visible, [tabindex]:visible'
        )
        ranked = []
        for i in range(min(candidates.count(), 240)):
            el = candidates.nth(i)
            try:
                info = self._control_meta(el)
                label = self._semantic_label(info)
                if info.get('disabled') or not label:
                    continue
                cart_terms = ['add to cart','add to bag','ajouter au panier','السلة','cart','panier']
                if any(norm(w) in label for w in cart_terms):
                    continue
                score = 0
                if any(norm(w) in label for w in PRODUCT_ORDER_NOW_WORDS): score += 12
                if any(norm(w) in label for w in ORDER_WORDS): score += 10
                if any(k in label for k in ('buy-btn','order-btn','order-button','checkout-btn','purchase-btn','submit-order')): score += 8
                if info.get('type') == 'submit': score += 2
                if info.get('role') == 'button': score += 1
                # A visible CTA with an explicit direct-purchase semantic signal wins;
                # generic "Buy" alone is accepted only when there is no cart signal.
                if score >= 8:
                    ranked.append((score, i, el, info))
            except Exception:
                continue

        ranked.sort(key=lambda x: x[0], reverse=True)
        for score, i, el, info in ranked[:12]:
            try:
                self.write(f'Analyzer direct CTA candidate score={score}: text={info.get("text","")[:70]} | id={info.get("id","")} | role={info.get("role","")}')
                el.scroll_into_view_if_needed(timeout=2500)
                before_url = page.url
                before_fields = self._has_customer_fields(page)
                el.click(timeout=6000)
                page.wait_for_timeout(700)
                # Success means the checkout appeared, URL changed, or a new visible
                # customer form became available.  Do not click another candidate after
                # a successful transition.
                if self._has_customer_fields(page) or page.url != before_url:
                    self.write('Analyzer selected the direct-order CTA and detected a checkout transition.')
                    return True
                if not before_fields and self._wait_for_checkout_stability(page, timeout=1800):
                    self.write('Analyzer selected the direct-order CTA; customer checkout appeared.')
                    return True
            except Exception:
                continue

        # Shopify's native Dynamic Checkout remains a supported direct-order action.
        try:
            shopify_cta = page.locator(
                '.shopify-payment-button__button:visible, .shopify-payment-button button:visible, '
                'button[name="checkout"]:visible, button#buy-btn:visible, [id*="buy-btn"]:visible'
            )
            for i in range(min(shopify_cta.count(), 10)):
                el = shopify_cta.nth(i)
                try:
                    if el.is_disabled():
                        continue
                except Exception:
                    pass
                self.write('Found Shopify/direct purchase control; using it without Add to Cart.')
                el.scroll_into_view_if_needed(timeout=3000)
                el.click(timeout=6000)
                page.wait_for_timeout(1000)
                return True
        except Exception:
            pass

        self.write('Analyzer could not identify a verified direct-order CTA; Add to Cart was not attempted.')
        return False

    def _try_add_to_cart(self, page):
        # Intentionally disabled: this application uses direct Order Now only.
        return False

    def _try_checkout_nav(self, page):
        # Intentionally disabled: no cart or generic checkout navigation is used.
        return False

    def _wait_for_checkout_stability(self, page, timeout=12000):
        """Wait for a usable customer checkout to settle after SPA/landing-page navigation.

        Hosted stores can render the form, replace it, then render it again. Instead of
        relying on a fixed sleep, require the recognized name+phone pair to be present
        for two consecutive checks. This is identical in headed and headless modes.
        """
        deadline = time.time() + (timeout / 1000.0)
        stable = 0
        while time.time() < deadline:
            try:
                if self._has_customer_fields(page):
                    stable += 1
                    if stable >= 2:
                        return True
                else:
                    stable = 0
            except Exception:
                stable = 0
            page.wait_for_timeout(250)
        return self._has_customer_fields(page)

    def _has_customer_fields(self, page):
        """Treat a page as checkout only when both a name and phone field are identified.
        A random pair of visible inputs (for example quantity + search) is not enough.
        """
        try:
            found = set()
            fields = page.locator("input:visible, textarea:visible")
            for i in range(min(fields.count(), 100)):
                el = fields.nth(i)
                try:
                    meta = el.evaluate("""e => ({name:e.name||'',id:e.id||'',ph:e.placeholder||'',
                        aria:e.getAttribute('aria-label')||'',label:e.labels&&e.labels.length?e.labels[0].innerText:'',
                        autocomplete:e.getAttribute('autocomplete')||''})""")
                    k = self._field_kind(meta)
                    if k in ('name', 'phone'):
                        found.add(k)
                except Exception:
                    continue
            return {'name', 'phone'}.issubset(found)
        except Exception:
            return False

    def _field_kind(self, meta):
        desc = norm(" ".join(str(meta.get(k, "")) for k in
                             ["name", "id", "ph", "aria", "label", "autocomplete"]))
        for candidate, aliases in ALIASES.items():
            if any(norm(alias) in desc for alias in aliases):
                return candidate
        # Common autocomplete attributes are often more reliable than translated labels.
        ac = norm(meta.get("autocomplete", ""))
        if ac in ("name", "given name", "family name"): return "name"
        if ac in ("tel", "mobile tel"): return "phone"
        if ac == "email": return "email"
        if ac in ("street address", "address line1"): return "address"
        return None

    def _select_options(self, loc):
        return loc.locator("option").evaluate_all("""os=>os.filter(o=>o.value && !o.disabled && !o.hidden)
            .map(o=>({value:o.value,text:(o.textContent||'').trim()}))""")

    def _fill_value_robust(self, loc, value, kind=''):
        """Fill a visible customer control and verify the DOM value.

        Some hosted checkout builders use controlled inputs and rerender the field
        after focus/input events. A plain Playwright fill can appear to succeed while
        the framework state remains empty. Use normal browser interaction first, then
        verify; if needed, dispatch the standard input/change events without bypassing
        the page application.
        """
        text = str(value)
        try:
            loc.scroll_into_view_if_needed(timeout=2500)
        except Exception:
            pass
        try:
            loc.click(timeout=2500)
        except Exception:
            pass
        try:
            loc.fill(text, timeout=5000)
        except Exception as e:
            self.write(f'Field fill failed ({kind or "field"}): {str(e)[:100]}')
            return False
        try:
            loc.press('Tab', timeout=1500)
        except Exception:
            pass
        try:
            actual = loc.input_value(timeout=1500)
            if actual == text:
                return True
        except Exception:
            pass
        try:
            loc.evaluate("""(e, v) => {
                const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set
                    || Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')?.set;
                if (setter) setter.call(e, v); else e.value = v;
                e.dispatchEvent(new Event('input', {bubbles:true}));
                e.dispatchEvent(new Event('change', {bubbles:true}));
                e.dispatchEvent(new Event('blur', {bubbles:true}));
            }""", text)
            actual = loc.input_value(timeout=1500)
            if actual == text:
                return True
        except Exception:
            pass
        return False

    def _page_inventory(self, page, label='page'):
        """Build a semantic inventory before acting.  The engine uses this to choose
        an interaction strategy from the controls actually rendered by the store.
        It never assumes one HTML implementation for every checkout builder.
        """
        inv = {'inputs': [], 'selects': [], 'buttons': [], 'links': [], 'frames': 0}
        try:
            inv['frames'] = len(page.frames)
        except Exception:
            pass
        for selector, bucket in [
            ('input:visible, textarea:visible', 'inputs'),
            ('select:visible', 'selects'),
            ('button:visible, [role=button]:visible, input[type=submit]:visible, input[type=button]:visible', 'buttons'),
            ('a:visible', 'links')]:
            try:
                loc = page.locator(selector)
                for i in range(min(loc.count(), 180)):
                    el = loc.nth(i)
                    try:
                        meta = el.evaluate("""e => ({
                            tag:e.tagName.toLowerCase(), type:(e.type||'').toLowerCase(),
                            text:(e.innerText||e.textContent||'').trim(),
                            name:e.getAttribute('name')||'', id:e.id||'',
                            aria:e.getAttribute('aria-label')||'', title:e.getAttribute('title')||'',
                            placeholder:e.getAttribute('placeholder')||'', role:e.getAttribute('role')||'',
                            autocomplete:e.getAttribute('autocomplete')||'',
                            required:!!e.required, disabled:!!e.disabled
                        })""")
                        inv[bucket].append(meta)
                    except Exception:
                        continue
            except Exception:
                continue
        self.write(f"Analyzer {label}: inputs={len(inv['inputs'])}, selects={len(inv['selects'])}, buttons={len(inv['buttons'])}, links={len(inv['links'])}, frames={inv['frames']}")
        return inv

    def _semantic_label(self, info):
        return norm(' '.join(str(info.get(k, '')) for k in
                             ('text','aria','title','name','id','placeholder','role','autocomplete')))

    def _field_candidates(self, page, kind):
        out = []
        loc = page.locator('input:visible, textarea:visible')
        for i in range(min(loc.count(), 160)):
            el = loc.nth(i)
            try:
                meta = el.evaluate("""e => ({tag:e.tagName,type:(e.type||'').toLowerCase(),name:e.name||'',id:e.id||'',
                    ph:e.placeholder||'',aria:e.getAttribute('aria-label')||'',
                    label:e.labels&&e.labels.length?e.labels[0].innerText:'',
                    autocomplete:e.getAttribute('autocomplete')||'',required:!!e.required,disabled:!!e.disabled})""")
                if meta['disabled'] or meta['type'] in ('hidden','submit','button','checkbox','radio','password','file'):
                    continue
                fk = self._field_kind(meta)
                if fk == kind:
                    out.append((el, meta))
            except Exception:
                continue
        return out

    def _fill_detected_fields(self, page, row):
        """Fill fields by semantic meaning, not by page-specific selectors.
        Every value is verified after interaction; missing phone is never invented.
        """
        count = 0
        filled = set()
        # Fill stable text fields first.  This is deliberately separate from
        # dependent location controls so a rerender cannot invalidate later locators.
        for kind in ('name', 'phone', 'email', 'address'):
            supplied = str(row.get(kind, '') or '').strip()
            for loc, meta in self._field_candidates(page, kind):
                if kind == 'phone' and not supplied:
                    self.write('Phone field detected but no phone value supplied; skipped rather than inventing a callable number.')
                    continue
                if not supplied:
                    continue
                if self._fill_value_robust(loc, supplied, kind):
                    filled.add(kind); count += 1
                    self.write(f'Analyzer filled {kind} using semantic field match.')
                    break

        # Native selects: identify by semantics and handle Wilaya -> Commune dependency.
        selects = page.locator('select:visible')
        native = []
        for i in range(min(selects.count(), 80)):
            sel = selects.nth(i)
            try:
                meta = sel.evaluate("""e=>({name:e.name||'',id:e.id||'',aria:e.getAttribute('aria-label')||'',
                    label:e.labels&&e.labels.length?e.labels[0].innerText:'',required:!!e.required,disabled:!!e.disabled})""")
                kind = self._field_kind(meta)
                native.append((kind, sel, meta))
            except Exception:
                continue

        row_auto = bool(row.get('_auto'))
        for wanted in ('wilaya', 'commune'):
            # Commune options are commonly repopulated after the Wilaya change.
            if wanted == 'commune':
                # Rescan the live DOM after the dependent-option wait performed just
                # after Wilaya selection. Never keep a locator captured before rerender.
                selects = page.locator('select:visible')
                native = []
                for i in range(min(selects.count(), 80)):
                    sel = selects.nth(i)
                    try:
                        meta = sel.evaluate("""e=>({name:e.name||'',id:e.id||'',aria:e.getAttribute('aria-label')||'',
                            label:e.labels&&e.labels.length?e.labels[0].innerText:'',required:!!e.required,disabled:!!e.disabled})""")
                        native.append((self._field_kind(meta), sel, meta))
                    except Exception:
                        continue

            for kind, sel, meta in native:
                if kind != wanted or meta['disabled']:
                    continue
                supplied = str(row.get(wanted, '') or '').strip()
                arabic = str(row.get(wanted + '_ar', '') or '').strip()
                latin = supplied if not re.search(r'[\u0600-\u06ff]', supplied) else ''
                if not arabic and re.search(r'[\u0600-\u06ff]', supplied):
                    arabic = supplied
                code = str(row.get('wilaya_code', '') or '').strip() if wanted == 'wilaya' else ''
                numeric_id = str(row.get('commune_id', '') or '').strip() if wanted == 'commune' else ''
                if not supplied and not arabic:
                    continue
                try:
                    opts = self._select_options(sel)
                    if not opts:
                        self.write(f'Analyzer: native {wanted} list is empty; waiting for rendered options.')
                        continue

                    chosen, how = match_option(
                        opts, latin=latin, arabic=arabic, code=code, numeric_id=numeric_id
                    )

                    # For Auto Generate rows only, if the exact bilingual alias is absent,
                    # do not type a fake value. The site-rendered list is the source of truth.
                    # Keep the missing-match diagnostic for Excel/imported rows.
                    if not chosen:
                        self.write(
                            f'Analyzer: native {wanted} has no matching option for '
                            f'"{supplied or arabic}"; no random location will be chosen.'
                        )
                        continue

                    # Playwright select_option emits the browser input/change events
                    # itself. Dispatching them again can trigger duplicate framework
                    # updates and race a dependent Commune dropdown.
                    sel.select_option(chosen['value'])
                    selected_value = sel.input_value(timeout=1500)
                    if selected_value != chosen['value']:
                        self.write(
                            f'Analyzer: native {wanted} selection did not persist '
                            f'(expected value {chosen["value"]!r}, got {selected_value!r}).'
                        )
                        continue
                    self._assert_main_page_usable(page, f"after selecting native {wanted}")
                    filled.add(wanted); count += 1
                    self.write(
                        f'Analyzer selected native {wanted}: {chosen["text"][:60]} [{how}]'
                    )

                    if wanted == 'wilaya':
                        # Wait for dependent native Commune options to refresh. If this
                        # store uses a custom widget instead, the custom-control pass
                        # below still handles it without choosing an arbitrary value.
                        self._wait_for_native_select_ready(page, 'commune', timeout=11000)
                    break
                except Exception as e:
                    if not page.url or page.url.strip().lower().startswith("about:blank"):
                        raise RuntimeError(f"Main store page became about:blank during native {wanted} selection; stopping safely.")
                    self.write(f'Analyzer native {wanted} interaction failed: {str(e)[:120]}')

        # Generic custom controls, including searchable popup widgets.
        for wanted in ('wilaya', 'commune', 'delivery', 'variant'):
            if wanted == 'commune' and 'wilaya' not in filled:
                continue
            if wanted in ('wilaya', 'commune') and wanted in filled:
                continue
            supplied = str(row.get(wanted, '') or '').strip()
            if wanted == 'wilaya' and supplied:
                original_wilaya = supplied
                supplied = wilaya_french_name(supplied)
                if supplied != original_wilaya:
                    self.write(f'Analyzer: converted Wilaya name to French: {original_wilaya} -> {supplied} (no numeric code).')
            elif wanted == 'commune' and supplied:
                original_commune = supplied
                supplied = commune_french_name(supplied)
                if not supplied:
                    self.write(f'Analyzer: could not resolve Arabic Commune "{original_commune}" to a French name; refusing to type Arabic or choose a random result.')
                    continue
                if supplied != original_commune:
                    self.write(f'Analyzer: converted Commune name to French: {original_commune} -> {supplied}.')
            if wanted in ('wilaya', 'commune') and not supplied:
                continue
            if self._handle_custom_semantic_control(page, wanted, supplied):
                self._assert_main_page_usable(page, f"after selecting custom {wanted}")
                filled.add(wanted); count += 1
                if wanted == 'wilaya':
                    # Let custom dependent widgets finish their async update before
                    # inspecting the Commune control.
                    page.wait_for_timeout(1000)
                    self._assert_main_page_usable(page, "while waiting for custom Commune options")

        # Other required/custom selects and radios are allowed to choose an option
        # that is actually rendered by the store.  Location fields are never random.
        for kind, sel, meta in native:
            if kind in ('wilaya', 'commune') or meta['disabled']:
                continue
            try:
                opts = self._select_options(sel)
                if not opts:
                    continue
                desc = norm(' '.join([meta['name'], meta['id'], meta['aria'], meta['label']]))
                if kind == 'delivery' or any(norm(w) in desc for w in VARIANT_WORDS) or meta.get('required'):
                    choice = opts[0]
                    sel.select_option(choice['value'])
                    filled.add(kind or 'variant'); count += 1
                    self.write(f'Analyzer selected rendered option for {kind or "required select"}: {choice["text"][:60]}')
            except Exception:
                continue

        try:
            radios = page.locator('input[type=radio]:visible:not(:disabled)')
            groups = {}
            for i in range(min(radios.count(), 60)):
                r = radios.nth(i)
                groups.setdefault(r.get_attribute('name') or f'group{i}', []).append(r)
            for name, group in groups.items():
                if group:
                    group[0].check(timeout=1800)
                    count += 1
                    self.write(f'Analyzer selected first rendered radio option in group {name}.')
        except Exception:
            pass

        self._assert_main_page_usable(page, "after semantic field filling")
        # Preserve the verified field kinds so run_batch can refuse a partial order.
        page._aot_filled_fields = set(filled)
        self.write('Analyzer filled field types: ' + (', '.join(sorted(filled)) if filled else 'none recognized'))
        return count

    def _validate_row_before_submit(self, page, row):
        """Refuse to submit rows whose recognized customer/location fields were not filled.

        The check is based on controls actually rendered by the store. It does not
        invent or randomly substitute a Wilaya/Commune when the store has no matching
        option. A skipped row is a row-level failure, not a batch-level failure.
        """
        filled = set(getattr(page, "_aot_filled_fields", set()))
        control_kinds = set()
        selectors = page.locator(
            "input:visible, textarea:visible, select:visible, "
            "[role=combobox]:visible, [aria-haspopup='listbox']:visible"
        )
        for i in range(min(selectors.count(), 240)):
            el = selectors.nth(i)
            try:
                meta = el.evaluate("""e => ({
                    name:e.getAttribute('name')||'', id:e.id||'', ph:e.getAttribute('placeholder')||'',
                    aria:e.getAttribute('aria-label')||'',
                    label:e.labels&&e.labels.length?e.labels[0].innerText:'',
                    autocomplete:e.getAttribute('autocomplete')||'',
                    role:e.getAttribute('role')||'', text:(e.innerText||e.textContent||'').slice(0,100)
                })""")
                kind = self._field_kind(meta)
                if kind:
                    control_kinds.add(kind)
            except Exception:
                continue

        required = ("name", "phone")
        missing = []
        for kind in required:
            supplied = str(row.get(kind, "") or "").strip()
            if not supplied:
                missing.append(f"{kind}: no value in row")
            elif kind in control_kinds and kind not in filled:
                missing.append(f"{kind}: visible field was not filled")
            elif kind not in control_kinds:
                missing.append(f"{kind}: checkout field was not detected")

        # Location values are part of the synthetic row. Enforce them whenever the
        # store exposes those controls, preventing a partial row from reaching submit.
        for kind in ("wilaya", "commune"):
            supplied = str(row.get(kind, "") or row.get(kind + "_ar", "") or "").strip()
            if kind in control_kinds:
                if not supplied:
                    missing.append(f"{kind}: no value in row")
                elif kind not in filled:
                    missing.append(f"{kind}: no matching rendered option / selection not verified")

        if missing:
            raise RowPreSubmitError("required checkout data not verified: " + "; ".join(missing))
        self.write("Pre-submit validation passed: name/phone and all rendered location fields are verified.")

    def _handle_custom_semantic_control(self, page, wanted, supplied):
        """Interact with custom combobox/dropdown widgets by observing their actual
        popup.  Strategy is discovered at runtime: ARIA listbox, native-looking popup,
        searchable popup, or plain visible rows.  No site/domain-specific selector is used.
        """
        controls = page.locator('[role=combobox]:visible, [aria-haspopup="listbox"]:visible, button:visible, input:visible, [role=button]:visible, div[tabindex]:visible')
        candidates = []
        for i in range(min(controls.count(), 260)):
            c = controls.nth(i)
            try:
                meta = c.evaluate("""e=>({tag:e.tagName.toLowerCase(),type:(e.type||'').toLowerCase(),
                    name:e.getAttribute('name')||'',id:e.id||'',aria:e.getAttribute('aria-label')||'',
                    label:e.getAttribute('aria-labelledby')||'',placeholder:e.getAttribute('placeholder')||'',
                    text:(e.innerText||e.textContent||'').trim(),role:e.getAttribute('role')||'',
                    disabled:!!e.disabled || e.getAttribute('aria-disabled')==='true'})""")
                if meta['disabled']:
                    continue
                desc = norm(' '.join([meta['name'],meta['id'],meta['aria'],meta['label'],meta['placeholder'],meta['text']]))
                kind = self._field_kind({**meta, 'label': meta.get('text','')})
                variant_match = wanted == 'variant' and any(norm(w) in desc for w in VARIANT_WORDS)
                if kind == wanted or variant_match:
                    # Prefer a real interactive trigger over generic wrapper divs.
                    # A wrapper containing the whole form can inherit the word
                    # 'Wilaya' from its descendants and is not a safe click target.
                    if meta['tag'] == 'div':
                        try:
                            has_interactive_child = c.locator(':scope button, :scope [role=combobox], :scope [aria-haspopup], :scope input').count() > 0
                            if has_interactive_child:
                                continue
                            if len(meta.get('text', '')) > 100:
                                continue
                        except Exception:
                            pass
                    priority = 0 if (meta['role'] == 'combobox' or meta['tag'] in ('button','input') or meta['role'] == 'button') else 1
                    candidates.append((priority, c, meta, kind))
            except Exception:
                continue
        if not candidates:
            return False

        candidates.sort(key=lambda item: item[0])
        for _priority, control, meta, kind in candidates:
            try:
                self.write(f'Analyzer: opening custom {wanted} control (id={meta.get("id","")}, role={meta.get("role","")}).')
                control.scroll_into_view_if_needed(timeout=2500)
                control.click(timeout=2500)
                page.wait_for_timeout(650)
                strategy = self._choose_popup_strategy(page, supplied)
                if strategy == 'search':
                    if self._select_from_search_popup(page, supplied):
                        return True
                elif strategy == 'aria':
                    if self._select_from_visible_options(page, supplied, prefer_aria=True):
                        return True
                elif strategy == 'rows':
                    if self._select_from_visible_options(page, supplied, prefer_aria=False):
                        return True
                # Some widgets expose a search input only after a second click/focus.
                if supplied and self._select_from_search_popup(page, supplied):
                    return True
            except Exception as e:
                self.write(f'Analyzer custom {wanted} candidate failed: {str(e)[:120]}')
        self.write(f'Analyzer: no verified custom {wanted} selection method succeeded for "{supplied}".')
        return False

    def _choose_popup_strategy(self, page, supplied=''):
        try:
            searches = page.locator('input:visible[placeholder*="search" i], input:visible[placeholder*="بحث" i], input:visible[aria-label*="search" i], input:visible[aria-label*="بحث" i], input:visible[type="search"]')
            if searches.count():
                return 'search'
        except Exception:
            pass
        try:
            if page.locator('[role=listbox]:visible [role=option]:visible, [role=listbox]:visible [role=option]').count():
                return 'aria'
        except Exception:
            pass
        return 'rows'

    def _select_from_search_popup(self, page, supplied):
        if not supplied:
            return False
        searches = page.locator('input:visible[placeholder*="search" i], input:visible[placeholder*="بحث" i], input:visible[aria-label*="search" i], input:visible[aria-label*="بحث" i], input:visible[type="search"]')
        if not searches.count():
            return False
        # Prefer the search box that is most recently visible/last in DOM: popup search
        # boxes are commonly appended after the form controls.
        for si in range(min(searches.count(), 8)-1, -1, -1):
            search = searches.nth(si)
            try:
                search.scroll_into_view_if_needed(timeout=1200)
                search.click(timeout=1200)
                search.fill(supplied, timeout=2500)
                search.press('End')
                self.write(f'Analyzer: typed "{supplied}" into visible dropdown Search.')
                page.wait_for_timeout(450)
                if self._select_from_visible_options(page, supplied, prefer_aria=True, anchor=search):
                    return True
                if self._select_from_visible_options(page, supplied, prefer_aria=False, anchor=search):
                    return True
            except Exception:
                continue
        return False

    def _select_from_visible_options(self, page, supplied, prefer_aria=False, anchor=None):
        """Select a real rendered dropdown row, not an arbitrary matching wrapper.

        Searchable widgets often render the result label in a nested span while
        the click handler is attached to its row. Restrict candidates to exact
        label matches below the search box, then click the nearest interactive
        row without force-clicking empty/covered space.
        """
        wanted = norm(supplied)
        if not wanted:
            return False

        anchor_box = None
        try:
            anchor_box = anchor.bounding_box() if anchor else None
        except Exception:
            pass

        selectors = (
            '[role=option]:visible, [role=menuitem]:visible, '
            '[role=listbox] li:visible, [role=listbox] button:visible, '
            'li:visible, button:visible, [tabindex]:visible, div:visible, span:visible'
        )
        loc = page.locator(selectors)
        candidates = []
        for i in range(min(loc.count(), 1200)):
            node = loc.nth(i)
            try:
                txt = (node.inner_text(timeout=150) or '').strip()
                nt = norm(txt)
                # Match the exact typed Wilaya first; allow a short result label
                # that contains it (for example 'Chlef - 02'). Do not deduplicate
                # nested spans: the smallest text node is often inside the real row.
                exact_match = nt == wanted
                contains_match = bool(wanted) and wanted in nt and len(nt) <= 90
                if not (exact_match or contains_match) or len(txt) > 90:
                    continue
                if node.get_attribute('aria-disabled') == 'true' or node.get_attribute('disabled') is not None:
                    continue
                bb = node.bounding_box()
                if not bb or bb['width'] < 8 or bb['height'] < 8:
                    continue
                if anchor_box:
                    # Result rows must be in the popup below the search field,
                    # not elsewhere on the page or inside the form itself.
                    if bb['y'] < anchor_box['y'] + anchor_box['height'] - 2:
                        continue
                    if abs((bb['x'] + bb['width']/2) - (anchor_box['x'] + anchor_box['width']/2)) > max(420, anchor_box['width'] * 2.5):
                        continue
                tag = node.evaluate('e => e.tagName.toLowerCase()')
                role = node.get_attribute('role') or ''
                candidates.append((node, txt, bb, tag, role))
            except Exception:
                continue

        if not candidates:
            self.write(f'Analyzer: no visible result matching typed location "{supplied}" found below dropdown search.')
            return False

        # Prefer semantic option/row controls. Otherwise prefer the smallest
        # exact-text node and walk only to its nearest plausible click target.
        candidates.sort(key=lambda x: (0 if x[4] in ('option', 'menuitem') else 1 if x[3] in ('li', 'button') else 2, 0 if norm(x[1]) == wanted else 1, x[2]['width'] * x[2]['height']))
        for node, txt, _bb, _tag, _role in candidates[:12]:
            targets = []
            try:
                # First use the result itself, then the closest ancestor that
                # actually behaves like an interactive row.
                targets.append(node)
                for level in range(1, 4):
                    anc = node.locator('xpath=' + '/'.join(['..'] * level))
                    if not anc.count():
                        break
                    info = anc.evaluate("e => ({tag:e.tagName.toLowerCase(), role:e.getAttribute('role')||'', tab:e.hasAttribute('tabindex'), click:!!e.onclick, cursor:getComputedStyle(e).cursor, text:(e.innerText||'').trim()})")
                    if len(info['text']) <= 90 and (info['role'] in ('option','menuitem','button') or info['tag'] in ('li','button') or info['tab'] or info['click'] or info['cursor'] == 'pointer'):
                        targets.append(anc)
                        break
            except Exception:
                pass

            for target in targets:
                try:
                    target.scroll_into_view_if_needed(timeout=1200)
                    # No force=True: a covered or non-interactive target must
                    # fail rather than clicking an unrelated point in the page.
                    target.click(timeout=1800)
                    page.wait_for_timeout(450)
                    popup_search = page.locator('input:visible[placeholder*="search" i], input:visible[placeholder*="بحث" i], input:visible[aria-label*="search" i], input:visible[aria-label*="بحث" i], input:visible[type="search"]')
                    popup_options = page.locator('[role=listbox]:visible, [role=option]:visible')
                    if popup_search.count() == 0 and popup_options.count() == 0:
                        self.write(f'Analyzer: selected exact dropdown option "{txt[:70]}" for "{supplied}" (popup closed).')
                        return True
                    try:
                        state = target.get_attribute('aria-selected') or target.get_attribute('aria-checked') or target.get_attribute('data-selected') or ''
                        if str(state).lower() in ('true', 'selected', '1'):
                            self.write(f'Analyzer: selected exact dropdown option "{txt[:70]}" for "{supplied}" (selected state).')
                            return True
                    except Exception:
                        pass
                    # If a DOM click ran but did not close the popup, retry at the
                    # center of this exact matched result/row using viewport X/Y.
                    bb = target.bounding_box()
                    if bb and bb['width'] >= 8 and bb['height'] >= 8:
                        cx = bb['x'] + bb['width'] / 2
                        cy = bb['y'] + bb['height'] / 2
                        self.write(f'Analyzer: retrying matched result by coordinates X={cx:.0f}, Y={cy:.0f}.')
                        page.mouse.click(cx, cy)
                        page.wait_for_timeout(450)
                        popup_search = page.locator('input:visible[placeholder*="search" i], input:visible[placeholder*="بحث" i], input:visible[aria-label*="search" i], input:visible[aria-label*="بحث" i], input:visible[type="search"]')
                        popup_options = page.locator('[role=listbox]:visible, [role=option]:visible')
                        if popup_search.count() == 0 and popup_options.count() == 0:
                            self.write(f'Analyzer: coordinate selection verified for "{txt[:70]}".')
                            return True
                except Exception:
                    # Coordinate fallback is derived ONLY from the bounding box of
                    # the exact typed result (or its interactive row), never from a
                    # blind fixed screen coordinate. This avoids clicking empty space.
                    try:
                        bb = target.bounding_box()
                        if bb and bb['width'] >= 8 and bb['height'] >= 8:
                            cx = bb['x'] + bb['width'] / 2
                            cy = bb['y'] + bb['height'] / 2
                            self.write(f'Analyzer: coordinate-clicking matched location "{txt[:50]}" at viewport X={cx:.0f}, Y={cy:.0f}.')
                            page.mouse.click(cx, cy)
                            page.wait_for_timeout(450)
                            popup_search = page.locator('input:visible[placeholder*="search" i], input:visible[placeholder*="بحث" i], input:visible[aria-label*="search" i], input:visible[aria-label*="بحث" i], input:visible[type="search"]')
                            popup_options = page.locator('[role=listbox]:visible, [role=option]:visible')
                            if popup_search.count() == 0 and popup_options.count() == 0:
                                self.write(f'Analyzer: coordinate selection verified for "{txt[:70]}".')
                                return True
                    except Exception:
                        pass
                    continue

        self.write(f'Analyzer: found "{supplied}" but could not click/verify its actual result row; refusing blank-area click.')
        return False

    def _fill(self, page, row):
        return self._fill_detected_fields(page, row)

    def _safe_lifecycle_url(self, value):
        """Remove query values from lifecycle logs while preserving route identity."""
        try:
            parts = urlsplit(str(value or ""))
            query_keys = [k for k, _ in parse_qsl(parts.query, keep_blank_values=True)]
            suffix = ("?" + "&".join(f"{k}=…" for k in query_keys[:12])) if query_keys else ""
            return f"{parts.scheme}://{parts.netloc}{parts.path}{suffix}" if parts.scheme or parts.netloc else (parts.path or str(value or ""))
        except Exception:
            return str(value or "")[:220]

    def _attach_page_lifecycle_monitor(self, context, page, label="browser"):
        """Pin each order attempt to its original tab and document.

        Popups/new pages are blocked at the JavaScript layer and closed as a
        last-resort browser-level fallback. The Navigation API blocks same-tab
        document navigations after the short bootstrap window, except a verified
        same-origin final form submission or a same-origin confirmation URL.
        """
        events = []
        blocked_popups = []
        page._aot_lifecycle_events = events
        page._aot_popup_pages = blocked_popups
        page._aot_blank_detected = False
        last_main_url = [page.url]

        probe = r"""(() => {
          try {
            if (window.__aotSameTabPolicyInstalled) return;
            Object.defineProperty(window, '__aotSameTabPolicyInstalled', {value:true});
            window.__aotFreezeEnabled = false;
            window.__aotFinalSubmitClicked = false;
            window.__aotNavAllowOnce = false;
            const emit = (name, detail) => {
              try { console.debug('[AOT_LIFECYCLE]', name, String(detail || '').slice(0, 500)); } catch (_) {}
            };
            const isBlank = value => {
              const text = String(value || '').trim().toLowerCase();
              return !text || text === 'about:blank' ||
                text.startsWith('about:blank?') || text.startsWith('about:blank#');
            };
            // Activate the freeze from the document-start script itself. This avoids
            // a Playwright page.evaluate race where a React/bootstrap navigation can
            // destroy the execution context at the exact 1-second boundary.
            if (!isBlank(location.href)) {
              window.setTimeout(() => {
                window.__aotFreezeEnabled = true;
                emit('automatic same-tab freeze activated', location.href);
              }, 1000);
            }
            const isConfirmation = value => {
              try {
                const u = new URL(String(value || ''), location.href);
                const text = (u.pathname + '?' + u.search).toLowerCase();
                return u.origin === location.origin &&
                  /(thank[-_]?you|thankyou|thanks|success|confirmation|order[-_]?confirmed|merci)/i.test(text);
              } catch (_) { return false; }
            };

            // Never create another tab/window from the store page.
            window.open = function(url) {
              emit('blocked window.open', String(url || 'about:blank'));
              return null;
            };

            // Keep ordinary links and checkout forms in this exact tab.
            document.addEventListener('click', event => {
              try {
                const link = event.target && event.target.closest
                  ? event.target.closest('a[target], area[target]') : null;
                if (link && String(link.getAttribute('target') || '').toLowerCase() === '_blank') {
                  link.setAttribute('target', '_self');
                  emit('forced same-tab link', link.href || '');
                }
              } catch (_) {}
            }, true);
            document.addEventListener('submit', event => {
              try {
                const form = event.target;
                if (form && form.getAttribute && String(form.getAttribute('target') || '').toLowerCase() === '_blank') {
                  form.setAttribute('target', '_self');
                  emit('forced same-tab form', form.action || location.href);
                }
              } catch (_) {}
            }, true);

            // Prefer pre-commit navigation interception. about:blank is blocked
            // even during bootstrap; after freeze, all cross-document navigation
            // is denied except a final same-origin form submit / confirmation URL.
            let navigationApiAvailable = false;
            try {
              if (window.navigation && typeof window.navigation.addEventListener === 'function') {
                navigationApiAvailable = true;
                window.navigation.addEventListener('navigate', event => {
                  try {
                    const target = String(event.destination && event.destination.url || '');
                    // Check blank URLs before same-document detection: about:blank#x
                    // and about:blank?x can be reported as same-document navigations.
                    if (isBlank(target)) {
                      event.preventDefault();
                      emit('blocked about:blank navigation', target || '(empty)');
                      return;
                    }
                    if (event.destination && event.destination.sameDocument) return;
                    if (!window.__aotFreezeEnabled) return;
                    let allowed = false;
                    if (window.__aotFinalSubmitClicked) {
                      let destination;
                      try { destination = new URL(target, location.href); } catch (_) { destination = null; }
                      const sameOrigin = !!destination && destination.origin === location.origin;
                      const isFormSubmission = event.formData !== null && event.formData !== undefined;
                      if (sameOrigin && (isFormSubmission || isConfirmation(target))) allowed = true;
                    }
                    if (!allowed) {
                      event.preventDefault();
                      emit('blocked frozen-page navigation', target);
                    } else {
                      window.__aotNavAllowOnce = true;
                      emit('allowed final checkout navigation', target);
                    }
                  } catch (error) {
                    try { event.preventDefault(); } catch (_) {}
                    emit('navigation policy error (blocked)', String(error));
                  }
                });
              }
            } catch (_) {}
            window.__aotNavigationApiAvailable = navigationApiAvailable;

            // Fallback for browsers/redirects that do not emit an interceptable
            // Navigation API event. Dismissal of the beforeunload dialog cancels it.
            window.addEventListener('beforeunload', event => {
              try {
                if (!window.__aotFreezeEnabled) return;
                if (window.__aotNavAllowOnce) {
                  window.__aotNavAllowOnce = false;
                  return;
                }
                // With Navigation API support, only its explicitly-approved final
                // navigation may unload the document. Without it, a verified final
                // click is the fallback signal; the Playwright route guard still
                // rejects non-confirmation document requests.
                if (!navigationApiAvailable && window.__aotFinalSubmitClicked) return;
                event.preventDefault();
                event.returnValue = '';
                emit('blocked beforeunload', location.href);
              } catch (_) {}
            }, true);
            window.addEventListener('pagehide', event =>
              emit('pagehide', location.href + ' | persisted=' + !!event.persisted));
          } catch (_) {}
        })();"""
        try:
            # Install into the initial about:blank document before page.goto().
            # The freeze flag is still false here, so the requested store URL can
            # load normally; however, a navigation back to about:blank is blocked.
            page.evaluate(probe)
            self.write(f"Same-tab policy installed in the initial browser tab ({label}) before store navigation.")
        except Exception as e:
            self.write(f"Initial-tab policy ({label}) could not be installed: {str(e)[:150]}")
        try:
            # Context-level init script installs the same policy in the store's
            # document and every future frame/page before their own scripts run.
            context.add_init_script(script=probe)
        except Exception as e:
            self.write(f"Same-tab context init script ({label}) could not be installed: {str(e)[:150]}")

        def record(kind, detail, immediate=True):
            item = {"time": time.strftime("%H:%M:%S"), "kind": kind, "detail": str(detail or "")[:420]}
            events.append(item)
            if len(events) > 250:
                del events[:-200]
            if immediate:
                self.write(f"Lifecycle ({label}): {kind}: {item['detail']}")

        def on_frame_navigated(frame):
            try:
                url = frame.url
                is_main = (frame == page.main_frame)
                safe_url = self._safe_lifecycle_url(url)
                if is_main:
                    previous = self._safe_lifecycle_url(last_main_url[0])
                    if url != last_main_url[0]:
                        record("main-frame navigation", f"{previous} -> {safe_url}")
                    last_main_url[0] = url
                    if not url or url.strip().lower().startswith("about:blank"):
                        page._aot_blank_detected = True
                        record("ERROR main page reached about:blank", "Unexpected blank navigation was observed; the row will stop and no further order action will run.")
                elif not url or url.strip().lower().startswith("about:blank"):
                    record("blank iframe navigation", f"frame={getattr(frame, 'name', '')!r}; url={safe_url}", immediate=False)
            except Exception as e:
                record("frame event error", str(e)[:140])

        def on_console(message):
            try:
                value = message.text or ""
                if "[AOT_LIFECYCLE]" in value:
                    record("page JavaScript lifecycle", value.replace("[AOT_LIFECYCLE]", "", 1).strip())
                elif message.type == "error":
                    record("page console error", value[:300])
            except Exception:
                pass

        def on_request_failed(request):
            try:
                if request.resource_type == "document":
                    try:
                        frame = request.frame
                        main = frame == page.main_frame
                    except Exception:
                        main = False
                    record("document request failed", f"main_frame={main}; url={self._safe_lifecycle_url(request.url)}; failure={request.failure or 'unknown'}")
            except Exception:
                pass

        def on_dialog(dialog):
            try:
                kind = dialog.type
                # Dismissing beforeunload cancels navigation. Accept simple alerts;
                # dismiss confirm/prompt dialogs so they cannot stall automation.
                if kind == "alert":
                    dialog.accept()
                    record("dialog accepted", "type=alert")
                else:
                    dialog.dismiss()
                    record("dialog dismissed", f"type={kind}; navigation kept on the pinned tab")
            except Exception as e:
                record("dialog handling error", str(e)[:140])

        page.on("framenavigated", on_frame_navigated)
        page.on("console", on_console)
        page.on("pageerror", lambda exc: record("page JavaScript exception", str(exc)[:300]))
        page.on("requestfailed", on_request_failed)
        page.on("dialog", on_dialog)
        page.on("crash", lambda: record("main page crashed", "Chromium reported a page crash."))
        page.on("close", lambda: record("main page closed", "The pinned main browser page was closed."))

        def on_new_page(new_page):
            if new_page == page:
                return
            try:
                initial_url = self._safe_lifecycle_url(new_page.url)
            except Exception:
                initial_url = "unavailable"
            blocked_popups.append(initial_url)
            if len(blocked_popups) > 30:
                del blocked_popups[:-20]
            record("blocked unexpected new page", f"initial_url={initial_url}; main page remains pinned at {self._safe_lifecycle_url(page.url)}")
            try:
                new_page.close(run_before_unload=False)
                record("unexpected page closed", "Popup/new tab was closed; the original store tab was not replaced.")
            except Exception as e:
                record("unexpected page close failed", str(e)[:140])

        context.on("page", on_new_page)
        self.write(f"Same-tab policy attached ({label}); popups/window.open blocked; main store tab pinned.")
        return events

    def _assert_main_page_usable(self, page, stage="workflow"):
        """Stop safely if the pinned main tab itself became blank or was closed."""
        try:
            if page.is_closed():
                raise RuntimeError(f"Main store page was closed during {stage}; no order action was attempted.")
            current = page.url
        except RuntimeError:
            raise
        except Exception as e:
            raise RuntimeError(f"Could not inspect the main store page during {stage}: {str(e)[:140]}")
        if (not current or current.strip().lower().startswith("about:blank")
                or bool(getattr(page, "_aot_blank_detected", False))):
            raise RuntimeError(
                f"Main store tab reached {current or 'an empty URL'} during {stage}. "
                "The same-tab policy failed to prevent a blank document; the row is stopped and no further order action will run."
            )
        return current

    def _log_page_lifecycle_summary(self, page, label="workflow"):
        try:
            current = self._safe_lifecycle_url(page.url)
            events = getattr(page, "_aot_lifecycle_events", [])
            popup_rows = getattr(page, "_aot_popup_pages", [])[-8:]
            live_pages = [p for p in page.context.pages if not p.is_closed()]
            self.write(
                f"Lifecycle summary ({label}): main={current}; live_pages={len(live_pages)}; "
                f"frames={len(page.frames)}; blocked_popups={popup_rows if popup_rows else 'none'}; events={len(events)}."
            )
            for event in events[-10:]:
                self.write(f"  lifecycle trace {event.get('time')} {event.get('kind')}: {event.get('detail')}")
        except Exception as e:
            self.write(f"Lifecycle summary ({label}) unavailable: {str(e)[:140]}")

    def _wait_for_native_select_ready(self, page, wanted, timeout=11000):
        """Wait for a native dependent select to be enabled with a stable option list."""
        started = time.time()
        last_signature = None
        stable_checks = 0
        found_control = False
        latest_count = 0
        while (time.time() - started) * 1000 < timeout:
            self._assert_main_page_usable(page, f"waiting for {wanted} options")
            try:
                selects = page.locator("select:visible")
                for index in range(min(selects.count(), 80)):
                    select = selects.nth(index)
                    try:
                        meta = select.evaluate("""e=>({name:e.name||'',id:e.id||'',aria:e.getAttribute('aria-label')||'',
                            label:e.labels&&e.labels.length?e.labels[0].innerText:'',disabled:!!e.disabled})""")
                        if self._field_kind(meta) != wanted:
                            continue
                        found_control = True
                        if meta["disabled"]:
                            continue
                        options = self._select_options(select)
                        latest_count = len(options)
                        if not options:
                            continue
                        signature = tuple((str(o.get("value", "")), norm_loose(o.get("text", ""))) for o in options)
                        if signature == last_signature:
                            stable_checks += 1
                        else:
                            last_signature = signature
                            stable_checks = 1
                        elapsed_ms = (time.time() - started) * 1000
                        # At least one second lets slower dependent API updates finish;
                        # three equal snapshots ensure the list is no longer rerendering.
                        if elapsed_ms >= 1000 and stable_checks >= 3:
                            self.write(f"Analyzer: native {wanted} dropdown ready with {len(options)} stable option(s) after {elapsed_ms:.0f}ms.")
                            return True
                    except Exception:
                        continue
            except Exception:
                pass
            page.wait_for_timeout(250)
        if found_control:
            self.write(f"Analyzer: native {wanted} dropdown did not become ready/stable within {timeout}ms (last usable option count={latest_count}); refusing to guess an option.")
        return False

    def _open_store(self, page, url):
        """Open the requested store, let its first document settle briefly, then
        return it for the normal checkout workflow.

        The original store URL is loaded normally. The init-script policy blocks
        about:blank and new windows from the first store document; ordinary redirects
        are allowed only during the short bootstrap interval. After 1000ms, the exact
        main document is frozen until the verified final order button is dispatched.
        """
        page.set_default_navigation_timeout(30000)
        page.set_default_timeout(7000)
        requested_url = url.strip()
        self.write("Opening store (navigation wait: commit)...")

        page.goto(url, wait_until="commit", timeout=30000)

        # Give the site's initial document a short, fixed bootstrap window. Ordinary
        # bootstrap redirects may finish during this interval, but about:blank and
        # popups remain blocked by the init script throughout.
        page.wait_for_timeout(1100)
        self.write("Store bootstrap window complete (1100ms); document-start timer has activated the same-tab freeze.")
        self.write("Same-tab document freeze is controlled by the document-start policy; no post-navigation evaluate is required.")

        # Install the hard document guard immediately after the bootstrap window,
        # before waiting for DOMContentLoaded, so the route layer has no gap.
        early_guard = self._install_pre_checkout_navigation_guard(page, requested_url)
        page._aot_precheckout_guard = early_guard

        current = page.url
        if not current or current.strip().lower().startswith("about:blank"):
            raise RuntimeError("Store did not produce a usable document within the initial bootstrap window.")

        from urllib.parse import urlsplit
        try:
            requested = urlsplit(requested_url)
            current_parts = urlsplit(current)
            same_store = (
                (requested.scheme, requested.netloc) == (current_parts.scheme, current_parts.netloc)
                and (requested.path or "/") == (current_parts.path or "/")
            )
        except Exception:
            same_store = False

        if not same_store:
            raise RuntimeError(f"Initial store navigation reached an unexpected page: {current}")

        try:
            page.wait_for_load_state("domcontentloaded", timeout=15000)
        except PlaywrightTimeoutError:
            self.write("DOM load is still pending; continuing because the requested store document is available.")

        ready = False
        for _ in range(20):
            try:
                state = page.evaluate("document.readyState")
                html_len = page.locator("html").count()
                if html_len or state in ("loading", "interactive", "complete"):
                    ready = True
                    break
            except Exception:
                pass
            page.wait_for_timeout(500)
        if not ready:
            raise RuntimeError("Store navigation produced no usable document; stopping safely.")

        try:
            body_count = page.locator("body").count()
            if body_count:
                self.write("Store document available; body locator detected.")
            else:
                self.write("Store document available; body locator not yet exposed. Continuing with DOM inspection.")
        except Exception:
            self.write("Store document available; continuing with DOM inspection.")
        self.write(f"Store ready: {page.url}")
        return page


    def _install_pre_checkout_navigation_guard(self, page, requested_url):
        """Keep the active product/checkout page from being replaced before submit.

        The initial store bootstrap is allowed by _open_store. Immediately after
        that short bootstrap window, every top-level document navigation is blocked
        before the verified final order button is dispatched. After that button is
        dispatched, only same-origin order submission requests and confirmation pages
        are permitted. XHR/fetch traffic is left alone for dynamic checkout fields.

        This guard deliberately stays installed through submit. It blocks routed HTTP
        document redirects; the Navigation API and beforeunload policy block special
        documents such as about:blank that may not create routable network requests.
        """
        protected_url = page.url
        try:
            from urllib.parse import urlsplit
            p = urlsplit(protected_url)
            protected_origin = (p.scheme, p.netloc)
        except Exception:
            protected_origin = None

        def _is_thankyou(target):
            try:
                tp = urlsplit(target)
                path = (tp.path or "").lower()
                query = (tp.query or "").lower()
                combined = path + "?" + query
                return any(token in combined for token in (
                    "thank-you", "thankyou", "thanks", "success", "confirmation", "order-confirmed", "merci"
                ))
            except Exception:
                return False

        def guard(route):
            try:
                req = route.request
                if req.resource_type != "document" or req.frame != page.main_frame:
                    return route.continue_()

                target = req.url
                submit_started = bool(getattr(guard, "submit_started", False))

                if not target or target.strip().lower().startswith("about:blank"):
                    self.write("Blocked about:blank document navigation; checkout tab remains active.")
                    return route.abort()

                try:
                    tp = urlsplit(target)
                    target_origin = (tp.scheme, tp.netloc)
                except Exception:
                    target_origin = None

                # The original document is frozen: same-URL reloads and ordinary
                # document redirects are blocked along with cross-site navigations.
                # Before the verified final order button is clicked, freeze every
                # top-level document navigation. XHR/fetch requests for dynamic
                # Wilaya/Commune controls are not document requests and continue.
                if not submit_started:
                    self.write(
                        f"Blocked pre-submit document navigation: {target[:220]} "
                        f"(same store tab remains at {protected_url[:180]})"
                    )
                    return route.abort()

                # Once the bot has initiated the final CTA, allow only the same-store
                # order POST/PUT/PATCH and a same-store thank-you/confirmation page.
                # Unrelated origins, about:blank, Cloudflare, login, and other redirects
                # remain blocked.
                if submit_started:
                    method = req.method.upper()
                    # Native checkout forms sometimes POST to /orders, /api/order,
                    # or another endpoint on the same store origin. The user has
                    # already triggered the verified final-order control, so permit
                    # that same-origin submission request while still blocking
                    # unrelated origins and ordinary pre-submit redirects.
                    same_store_origin = target_origin == protected_origin
                    if method in ("POST", "PUT", "PATCH") and same_store_origin:
                        self.write(f"Allowed same-store final submission request: {method} {target[:220]}")
                        return route.continue_()
                    if same_store_origin and _is_thankyou(target):
                        self.write(f"Allowed final order confirmation navigation: {target[:220]}")
                        return route.continue_()

                self.write(
                    f"Blocked unexpected page navigation: {target[:220]} "
                    f"(checkout remains at {protected_url[:180]})"
                )
                return route.abort()
            except Exception as e:
                try:
                    req = route.request
                    if req.resource_type == "document" and req.frame == page.main_frame:
                        self.write("Pre-checkout guard classification failed; blocking main-frame navigation: " + str(e)[:150])
                        return route.abort()
                    return route.continue_()
                except Exception:
                    self.write("Pre-checkout navigation guard error: " + str(e)[:160])
                    return None

        guard.submit_started = False
        try:
            page.route("**/*", guard)
            self.write(f"Pre-checkout navigation guard enabled at: {protected_url}")
            return guard
        except Exception as e:
            self.write("Could not enable pre-checkout navigation guard: " + str(e)[:160])
            return None

    def _install_pre_submit_navigation_guard(self, page):
        """Block unexpected top-level document redirects before final order submit.

        The guard is installed only after the customer checkout is populated. It protects
        the current checkout URL/path from server/JS document redirects while fields are
        being prepared. It is explicitly removed immediately before _submit(), allowing
        the legitimate order confirmation navigation to proceed normally. Subresource
        requests (XHR/fetch/scripts/images) are not blocked.
        """
        protected_url = page.url
        try:
            from urllib.parse import urlsplit
            parts = urlsplit(protected_url)
            protected_origin_path = (parts.scheme, parts.netloc, parts.path)
        except Exception:
            protected_origin_path = None

        def guard(route):
            try:
                req = route.request
                if req.resource_type != "document" or req.frame != page.main_frame:
                    return route.continue_()
                target = req.url
                try:
                    from urllib.parse import urlsplit
                    tp = urlsplit(target)
                    target_origin_path = (tp.scheme, tp.netloc, tp.path)
                except Exception:
                    target_origin_path = None
                if protected_origin_path is not None and target_origin_path == protected_origin_path:
                    return route.continue_()
                self.write(
                    f"Blocked unexpected pre-submit page redirect: {target[:220]} "
                    f"(checkout remains at {protected_url[:180]})"
                )
                return route.abort()
            except Exception as e:
                try:
                    return route.continue_()
                except Exception:
                    self.write("Pre-submit navigation guard error: " + str(e)[:160])
                    return None

        try:
            page.route("**/*", guard)
            self.write(f"Pre-submit navigation guard enabled at: {protected_url}")
            return guard
        except Exception as e:
            self.write("Could not enable pre-submit navigation guard: " + str(e)[:160])
            return None

    def _remove_pre_checkout_navigation_guard(self, page, guard):
        if guard is None:
            return
        try:
            page.unroute("**/*", guard)
            self.write("Pre-checkout navigation guard disabled; final order submit is now allowed.")
        except Exception as e:
            self.write("Could not disable pre-checkout navigation guard: " + str(e)[:160])

    def _remove_pre_submit_navigation_guard(self, page, guard):
        if guard is None:
            return
        try:
            page.unroute("**/*", guard)
            self.write("Pre-submit navigation guard disabled; final order submit is now allowed.")
        except Exception as e:
            self.write("Could not disable pre-submit navigation guard: " + str(e)[:160])

    def _install_submission_network_monitor(self, page, events):
        """Capture safe request/response metadata around the final submit click.

        We intentionally record method, URL and status only; request payloads and
        response bodies are not logged because they may contain customer data.
        """
        def on_request(request):
            try:
                method = (request.method or "").upper()
                if method in {"GET", "POST", "PUT", "PATCH"} and any(token in request.url.lower() for token in ("checkout", "order", "commande", "express")):
                    events.append({"kind": "request", "method": method, "url": request.url})
            except Exception:
                pass

        def on_response(response):
            try:
                method = (response.request.method or "").upper()
                if method in {"GET", "POST", "PUT", "PATCH"} and any(token in response.url.lower() for token in ("checkout", "order", "commande", "express")):
                    item = {"kind": "response", "method": method, "url": response.url, "status": response.status}
                    low = response.url.lower()
                    if any(token in low for token in ("checkout", "order", "commande", "purchase", "buy", "submit")):
                        try:
                            ctype = (response.headers.get("content-type") or "").lower()
                            if "json" in ctype:
                                data = response.json()
                                if isinstance(data, dict):
                                    safe = {}
                                    for key in ("code", "detail", "message", "error", "status"):
                                        val = data.get(key)
                                        if isinstance(val, (str, int, float, bool)) or val is None:
                                            if val is not None:
                                                safe[key] = str(val)[:300]
                                    if safe:
                                        item["safe_body"] = safe
                        except Exception:
                            pass
                    events.append(item)
            except Exception:
                pass

        page.on("request", on_request)
        page.on("response", on_response)

    def _log_session_network_events(self, events, label):
        relevant = [e for e in events if e.get("kind") in {"request", "response"}]
        if not relevant:
            self.write(f"Checkout/session network diagnostics ({label}): none observed.")
            return
        parts = [f"{e.get('method')} {e.get('url')} [{e.get('status', 'request')}]" for e in relevant[-12:]]
        self.write(f"Checkout/session network diagnostics ({label}): " + "; ".join(parts))

    def _log_checkout_form_metadata(self, page, label):
        try:
            forms = page.locator("form:visible")
            rows = []
            for i in range(min(forms.count(), 12)):
                form = forms.nth(i)
                try:
                    meta = form.evaluate("""e => ({action:e.getAttribute('action')||'', method:e.getAttribute('method')||'', id:e.id||'', name:e.getAttribute('name')||'', hidden:Array.from(e.querySelectorAll('input[type=hidden]')).map(x=>x.name||x.id||'').filter(Boolean).slice(0,20)})""")
                    if meta.get("action") or meta.get("hidden") or meta.get("id") or meta.get("name"):
                        rows.append(meta)
                except Exception:
                    pass
            self.write(f"Checkout form metadata ({label}): {rows[:8] if rows else 'no visible form metadata found.'}")
        except Exception:
            self.write(f"Checkout form metadata ({label}): inspection unavailable.")

    def _log_session_state(self, page, label):
        """Log only non-secret session diagnostics; never log cookie/token values."""
        try:
            cookies = page.context.cookies()
            names = [c.get("name", "") for c in cookies if c.get("name")]
            session_like = [n for n in names if any(t in n.lower() for t in ("session", "csrf", "token", "auth", "xsrf"))]
            self.write(f"Session diagnostics ({label}): cookies={len(names)}; cookie names={names[:20]}; session-like cookie names={session_like[:12]}")
        except Exception:
            self.write(f"Session diagnostics ({label}): cookie inspection unavailable.")
        try:
            storage = page.evaluate("""() => ({
                localStorageKeys: Object.keys(localStorage || {}).filter(k => /session|csrf|token|auth|xsrf/i.test(k)).slice(0, 20),
                sessionStorageKeys: Object.keys(sessionStorage || {}).filter(k => /session|csrf|token|auth|xsrf/i.test(k)).slice(0, 20)
            })""")
            self.write(f"Session diagnostics ({label}): relevant storage keys={storage}")
        except Exception:
            pass

    def _verify_order_creation(self, page, network_events):
        """Verify asynchronous or navigational order creation without assuming success."""
        initial_url = page.url
        initial_body = ""
        try:
            initial_body = norm(page.locator("body").inner_text(timeout=3000))
        except Exception:
            pass

        # Poll for up to 10 seconds because custom checkout implementations often
        # update the DOM asynchronously after the button click.
        for _ in range(20):
            page.wait_for_timeout(500)
            try:
                body = norm(page.locator("body").inner_text(timeout=2500))
            except Exception:
                body = ""
            current_url = str(page.url or "")
            current_url_raw = current_url.lower()
            success_terms = [norm(w) for w in SUCCESS_WORDS]
            # Do not count success copy that was already visible before the click.
            success_text = any(term and term in body and term not in initial_body for term in success_terms)
            # Do not count an order/reference already printed on the checkout before
            # submission; only a newly appearing reference is evidence.
            reference_matches = re.findall(r"\b(?:order|commande|reference|ref)[\s#:-]*[a-z0-9-]{4,}\b", body, re.I)
            order_ref = any(norm(match) not in initial_body for match in reference_matches)
            # Generic /order or /commande paths are often the checkout itself, not
            # a success page. Require a URL change plus an explicit confirmation cue.
            confirmation_url = (
                current_url_raw != str(initial_url or "").lower()
                and any(token in current_url_raw for token in (
                    "thank-you", "thankyou", "thanks", "success", "confirmation",
                    "order-confirmed", "merci"
                ))
            )

            # If the checkout's customer/order controls disappear after the click,
            # that is useful secondary evidence, but never sufficient by itself.
            checkout_gone = False
            try:
                checkout_gone = page.locator(
                    "input:visible, textarea:visible, select:visible"
                ).count() == 0
            except Exception:
                pass

            if success_text or order_ref or confirmation_url:
                return ("order creation evidence detected",
                        f"url={page.url}; success_text={success_text}; order_reference={bool(order_ref)}; confirmation_url={confirmation_url}")

            # Detect a substantial post-submit DOM change and keep waiting rather
            # than prematurely declaring failure.
            if current_url != initial_url and body != initial_body:
                continue
            if checkout_gone and body != initial_body:
                continue

        # Network evidence is useful for diagnosing JS/AJAX checkouts. A 2xx
        # response on an order/checkout-like endpoint is reported as submission
        # network evidence, but is deliberately NOT promoted to confirmed order
        # creation unless the page also exposes confirmation evidence.
        response_events = [e for e in network_events if e.get("kind") == "response"]
        orderish = [e for e in response_events if any(
            token in e.get("url", "").lower()
            for token in ("order", "checkout", "submit", "commande", "purchase", "buy")
        )]
        successful_orderish = [e for e in orderish if 200 <= int(e.get("status", 0)) < 300]
        if successful_orderish:
            urls = "; ".join(
                f"{e.get('method')} {e.get('url')} [{e.get('status')}]"
                for e in successful_orderish[-3:]
            )
            return ("submit sent; order confirmation not verified",
                    f"url={page.url}; successful order/checkout network response(s): {urls}; no success text, order reference, or confirmation URL")

        if response_events:
            summary_parts = []
            has_server_403 = False
            has_rate_limit = False
            has_auth_denial = False
            has_session_expired = False
            for e in response_events[-5:]:
                status = int(e.get("status", 0) or 0)
                part = f"{e.get('method')} {e.get('url')} [{status}]"
                safe = e.get("safe_body") or {}
                safe_text = json.dumps(safe, ensure_ascii=False, separators=(",", ":")) if safe else ""
                orderish_url = any(token in e.get("url", "").lower() for token in ("order", "checkout", "submit", "commande", "purchase", "buy"))
                if status == 403 and orderish_url:
                    has_server_403 = True
                    if "session expired" in safe_text.lower():
                        has_session_expired = True
                if status == 429:
                    has_rate_limit = True
                if status == 401 and orderish_url:
                    has_auth_denial = True
                if safe:
                    part += " body=" + safe_text
                summary_parts.append(part)
            summary = "; ".join(summary_parts)
            if has_rate_limit:
                return ("submit rejected by server (429)",
                        f"url={page.url}; POST/PUT/PATCH response(s): {summary}; server rate limit received; no automatic retry will be made")
            if has_auth_denial:
                return ("submit rejected by server (401)",
                        f"url={page.url}; POST/PUT/PATCH response(s): {summary}; authentication required; no automatic retry will be made")
            if has_server_403 and has_session_expired:
                return ("submit rejected by server (403)",
                        f"url={page.url}; POST/PUT/PATCH response(s): {summary}; server reported session expired; no success text, order reference, or confirmation URL")
            if has_server_403:
                return ("submit rejected by server (403)",
                        f"url={page.url}; POST/PUT/PATCH response(s): {summary}; server rejected the order request; no success text, order reference, or confirmation URL")
            return ("submit clicked; confirmation not verified",
                    f"url={page.url}; POST/PUT/PATCH response(s): {summary}; no success text, order reference, or confirmation URL")

        requests = [e for e in network_events if e.get("kind") == "request"]
        if requests:
            summary = "; ".join(
                f"{e.get('method')} {e.get('url')}" for e in requests[-5:]
            )
            return ("submit clicked; confirmation not verified",
                    f"url={page.url}; submit click produced request(s) but no response captured: {summary}")

        return ("submit clicked; no submission request detected",
                f"url={page.url}; no POST/PUT/PATCH request observed after 10s and no success text, order reference, or confirmation URL")


    def _dispatch_direct_checkout_click(self, page, control):
        """Dispatch the verified checkout control without waiting on Playwright's
        actionability/navigation completion. The submission result is verified
        separately by _verify_order_creation()."""
        try:
            info = self._control_meta(control)
        except Exception:
            info = {}
        guard = getattr(page, "_aot_precheckout_guard", None)
        if guard is not None:
            guard.submit_started = True
        # Mark the side-effect boundary before JS dispatch. If navigation destroys
        # the execution context during el.click(), verification runs once and the row
        # is never clicked a second time automatically.
        page._aot_submit_attempted = True
        try:
            result = control.evaluate("""el => {
                if (!el) return {ok:false, reason:'element-missing'};
                const text = (el.innerText || el.value || '').trim();
                const disabled = !!el.disabled || el.getAttribute('aria-disabled') === 'true';
                if (disabled) return {ok:false, reason:'disabled', text};
                el.scrollIntoView({block:'center', inline:'center'});
                window.__aotFinalSubmitClicked = true;
                window.__aotNavAllowOnce = false;
                el.click();
                return {ok:true, text, tag:el.tagName, id:el.id || '', type:el.getAttribute('type') || ''};
            }""")
            if result and result.get("ok"):
                self.write(
                    f"Bot direct checkout click executed: text={result.get('text','')[:70]} | "
                    f"id={result.get('id','')} | type={result.get('type','')}"
                )
                self.write("Final-order navigation allowance activated by the verified checkout button only.")
                return True
            self.write(f"Bot direct checkout click not executed: {result}")
            page._aot_submit_attempted = False
            if guard is not None:
                guard.submit_started = False
        except Exception as e:
            self.write("Bot direct checkout click result is uncertain: " + str(e)[:220])
            self.write("The button will not be clicked again automatically; submission verification will run once.")
            return True
        return False

    def _click_verified_order_form(self, page):
        """Use the already-verified customer form instead of re-ranking page CTAs."""
        try:
            forms = page.locator("form#order-form:visible, form[id='order-form']")
            if forms.count() == 0:
                forms = page.locator("form:visible")
            for fi in range(min(forms.count(), 20)):
                form = forms.nth(fi)
                try:
                    fields = form.locator("input:visible, textarea:visible")
                    kinds = set()
                    for j in range(min(fields.count(), 100)):
                        meta = fields.nth(j).evaluate("""e=>({
                            name:e.name||'',id:e.id||'',ph:e.placeholder||'',
                            aria:e.getAttribute('aria-label')||'',
                            label:e.labels&&e.labels.length?e.labels[0].innerText:'',
                            autocomplete:e.getAttribute('autocomplete')||''
                        })""")
                        k = self._field_kind(meta)
                        if k:
                            kinds.add(k)
                    if not {"name", "phone"}.issubset(kinds):
                        continue

                    # Exact checkout CTA priority: when the verified customer form
                    # contains the visible "أطلب الآن" button shown on the checkout,
                    # use it immediately instead of searching/ranking other controls.
                    direct_cta = form.locator("button:visible, input[type=submit]:visible, [role=button]:visible")
                    for bi in range(min(direct_cta.count(), 50)):
                        btn = direct_cta.nth(bi)
                        try:
                            meta = self._control_meta(btn)
                            text_value = (meta.get("text") or "").strip()
                            if text_value == "أطلب الآن" and self._is_order_button(btn, checkout_context=True):
                                self.write("Found direct checkout CTA: أطلب الآن; clicking immediately.")
                                if self._dispatch_direct_checkout_click(page, btn):
                                    return True
                        except Exception:
                            continue

                    # Prefer the stable ID/type observed in the diagnostics.
                    preferred = form.locator(
                        "button#buy-btn[type='submit']:visible, "
                        "button#buy-btn:visible, "
                        "input#buy-btn[type='submit']:visible, "
                        "button[type='submit']:visible, "
                        "input[type='submit']:visible"
                    )
                    for bi in range(min(preferred.count(), 20)):
                        btn = preferred.nth(bi)
                        if self._is_order_button(btn, checkout_context=True):
                            info = self._control_meta(btn)
                            self.write(
                                f"Found verified final order button in order-form: "
                                f"text={info.get('text','')[:70]} | id={info.get('id','')} | type={info.get('type','')}"
                            )
                            # Direct final-CTA path: once this verified checkout button is
                            # found, execute the DOM click immediately. Submission result is
                            # verified separately; do not treat a Playwright actionability timeout
                            # as a successful order.
                            if self._dispatch_direct_checkout_click(page, btn):
                                return True

                    # Fallback only inside the same verified form.
                    buttons = form.locator("button:visible, input[type=submit]:visible, [role=button]:visible")
                    for bi in range(min(buttons.count(), 50)):
                        btn = buttons.nth(bi)
                        if self._is_order_button(btn, checkout_context=True):
                            info = self._control_meta(btn)
                            self.write(
                                f"Found verified final order control inside order-form: "
                                f"text={info.get('text','')[:70]} | id={info.get('id','')}"
                            )
                            if self._dispatch_direct_checkout_click(page, btn):
                                return True
                except Exception:
                    continue
        except Exception as e:
            self.write("Verified order-form submit detection error: " + str(e)[:160])
        return False

    def _submit(self, page):
        """Find the real final-order control inside a bounded checkout scope.

        The checkout on some stores is not a normal HTML form: the name/phone fields
        can be several nested containers away from the final CTA. We therefore climb
        only through ancestors of the recognized customer fields (never the whole page),
        and choose the smallest ancestor that contains an order-like control or clear
        checkout markers. This keeps the click scoped while handling custom markup.
        """
        try:
            # 1) First use the exact verified order form/button path. This avoids
            # re-ranking a header/sticky "أطلب الآن" CTA as the final submit.
            if self._click_verified_order_form(page):
                return True

            # 2) Prefer a real form containing both customer fields.
            forms = page.locator("form:visible")
            for fi in range(min(forms.count(), 40)):
                form = forms.nth(fi)
                try:
                    fields = form.locator("input:visible, textarea:visible")
                    kinds = set()
                    for j in range(min(fields.count(), 120)):
                        meta = fields.nth(j).evaluate("""e => ({name:e.name||'',id:e.id||'',ph:e.placeholder||'',
                            aria:e.getAttribute('aria-label')||'',label:e.labels&&e.labels.length?e.labels[0].innerText:'',
                            autocomplete:e.getAttribute('autocomplete')||''})""")
                        k = self._field_kind(meta)
                        if k:
                            kinds.add(k)
                    if not {"name", "phone"}.issubset(kinds):
                        continue
                    buttons = form.locator("button:visible, input[type=submit]:visible, [role=button]:visible, a:visible")
                    for bi in range(min(buttons.count(), 80)):
                        btn = buttons.nth(bi)
                        if self._is_order_button(btn):
                            self.write("Found verified order button inside the customer checkout form.")
                            if self._dispatch_direct_checkout_click(page, btn):
                                return True
                    form_id = form.get_attribute("id")
                    if form_id:
                        external = page.locator(
                            f'button[form="{form_id}"]:visible, input[type=submit][form="{form_id}"]:visible, [role=button][form="{form_id}"]:visible'
                        )
                        for bi in range(min(external.count(), 40)):
                            btn = external.nth(bi)
                            if self._is_order_button(btn):
                                self.write("Found verified submit button associated with the customer form.")
                                if self._dispatch_direct_checkout_click(page, btn):
                                    return True
                except Exception:
                    continue

            # 2) Custom checkout: find the recognized name + phone pair.
            fields = page.locator("input:visible, textarea:visible")
            name_field = phone_field = None
            for i in range(min(fields.count(), 160)):
                el = fields.nth(i)
                try:
                    meta = el.evaluate("""e => ({name:e.name||'',id:e.id||'',ph:e.placeholder||'',
                        aria:e.getAttribute('aria-label')||'',label:e.labels&&e.labels.length?e.labels[0].innerText:'',
                        autocomplete:e.getAttribute('autocomplete')||''})""")
                    kind = self._field_kind(meta)
                    if kind == "name" and name_field is None:
                        name_field = el
                    elif kind == "phone" and phone_field is None:
                        phone_field = el
                except Exception:
                    continue

            if name_field is None or phone_field is None:
                self.write("Checkout scope could not be established: both name and phone fields were not found.")
                return False

            # Do not page-wide rank here: a sticky/header "أطلب الآن" can score
            # highly while only scrolling to the form. The verified form path above
            # is authoritative; custom checkout falls through to bounded ancestors.
            # Walk only the DOM ancestors of the customer fields. Each candidate is
            # a Locator, so Playwright locator serialization is never involved.
            ancestors = name_field.locator("xpath=ancestor::*")
            ancestor_count = min(ancestors.count(), 30)
            chosen_scope = None
            chosen_reason = ""
            fallback_scope = None
            fallback_reason = ""
            diagnostic_rows = []

            for ai in range(ancestor_count):
                anc = ancestors.nth(ai)
                try:
                    # Must contain the phone field too; this keeps the scope tied to
                    # the actual customer checkout rather than unrelated page sections.
                    if not anc.locator("input:visible, textarea:visible").count():
                        continue
                    # Verify the phone field is inside this ancestor without passing a
                    # Playwright Locator through evaluate(). The old implementation did
                    # that and could silently fail/skip every ancestor. Give the phone
                    # element a temporary marker, then query only inside this ancestor.
                    marker = "data-aot-phone-scope"
                    phone_field.evaluate("(e, a) => e.setAttribute(a, '1')", marker)
                    try:
                        contains_phone = anc.locator(f'[{marker}="1"]').count() > 0
                    finally:
                        try:
                            phone_field.evaluate("(e, a) => e.removeAttribute(a)", marker)
                        except Exception:
                            pass
                    if not contains_phone:
                        continue

                    controls = anc.locator("button:visible, input[type=submit]:visible, input[type=button]:visible, [role=button]:visible, a:visible")
                    cc = min(controls.count(), 100)
                    order_found = False
                    checkout_marker = False
                    samples = []
                    best_local_score = -999
                    for ci in range(cc):
                        c = controls.nth(ci)
                        try:
                            info = self._control_meta(c)
                            label = norm(" ".join([info['text'], info['aria'], info['title'], info['name'], info['id'], info['type']]))
                            if len(samples) < 12 and (label or info['type'] or info['role']):
                                samples.append(info)
                            best_local_score = max(best_local_score, self._action_score(info, checkout_context=True))
                        except Exception:
                            continue
                    order_found = best_local_score >= 8
                    try:
                        scope_text = norm(anc.inner_text(timeout=800))[:3000]
                        checkout_marker = any(m in scope_text for m in [
                            norm("ملخص الطلبية"), norm("order summary"), norm("résumé de la commande"),
                            norm("checkout"), norm("commande"), norm("delivery"), norm("livraison")
                        ])
                    except Exception:
                        scope_text = ""

                    diagnostic_rows.append((ai + 1, cc, order_found, checkout_marker, samples))
                    # Do not stop at the first checkout-marker ancestor. A custom
                    # checkout can place the customer fields and the final order CTA
                    # in different child branches of a larger wrapper. Scan all
                    # ancestors and prefer the smallest ancestor that actually
                    # contains an order-like control. Only fall back to a checkout
                    # marker scope after the full ancestor scan.
                    if order_found and chosen_scope is None:
                        # First/smallest ancestor containing the real order CTA wins.
                        chosen_scope = anc
                        chosen_reason = f"ancestor level {ai+1} contains an order-like control"
                    elif checkout_marker:
                        # Keep the outermost checkout-marked ancestor as a fallback
                        # only if no ancestor contains an order CTA.
                        fallback_scope = anc
                        fallback_reason = f"ancestor level {ai+1} contains checkout markers (fallback)"
                except Exception:
                    continue

            if chosen_scope is None and fallback_scope is not None:
                chosen_scope = fallback_scope
                chosen_reason = fallback_reason

            if chosen_scope is not None:
                self.write(f"Bounded checkout scope selected: {chosen_reason}.")
                controls = chosen_scope.locator("button:visible, input[type=submit]:visible, input[type=button]:visible, [role=button]:visible, a:visible")
                visible_count = min(controls.count(), 100)
                self.write(f"Inspecting {visible_count} visible control(s) inside bounded customer checkout container:")
                shown = 0
                for ci in range(visible_count):
                    c = controls.nth(ci)
                    try:
                        info = c.evaluate("""e => ({text:(e.innerText||e.textContent||'').trim(),
                            type:e.getAttribute('type')||'', role:e.getAttribute('role')||'',
                            aria:e.getAttribute('aria-label')||'', name:e.getAttribute('name')||'', id:e.id||'',
                            disabled:!!e.disabled})""")
                        if info['disabled']:
                            continue
                        label = norm(" ".join([info['text'], info['aria'], info['name'], info['id'], info['type']]))
                        shown += 1
                        if shown <= 30:
                            self.write(f"  control {shown}: text={info['text'][:80]} | type={info['type']} | role={info['role']} | aria={info['aria'][:60]} | name={info['name']} | id={info['id']}")
                        score = self._action_score(info, checkout_context=True)
                        if score >= 8:
                            self.write("Found verified generic direct-order control in the bounded customer checkout container.")
                            c.scroll_into_view_if_needed(timeout=3000)
                            if self._dispatch_direct_checkout_click(page, c):
                                return True
                    except Exception:
                        continue

            # If no scope was selected, emit compact ancestor diagnostics so the next
            # run explains exactly where the order CTA sits relative to name/phone.
            if diagnostic_rows:
                self.write("No order CTA found in the first 30 name/phone ancestor scopes.")
                for level, cc, order_found, marker, samples in diagnostic_rows[-8:]:
                    self.write(f"  ancestor {level}: controls={cc}, order_like={order_found}, checkout_markers={marker}")
                    for info in samples[:4]:
                        self.write(f"    control: text={info['text'][:60]} | type={info['type']} | role={info['role']} | aria={info['aria'][:40]} | id={info['id']}")
        except Exception as e:
            self.write("Checkout submit detection error: " + str(e)[:180])

        self.write("No verified order button was found inside the bounded customer checkout scope; no page-wide button was clicked.")
        return False

    def _control_meta(self, btn):
        return btn.evaluate("""e => ({
            text:(e.innerText||e.textContent||'').trim(),
            aria:e.getAttribute('aria-label')||'', title:e.getAttribute('title')||'',
            value:e.value||'', name:e.getAttribute('name')||'', id:e.id||'',
            type:(e.getAttribute('type')||'').toLowerCase(), role:e.getAttribute('role')||'',
            cls:e.className && typeof e.className === 'string' ? e.className : '',
            disabled:!!e.disabled, form:e.getAttribute('form')||''
        })""")

    def _action_score(self, info, checkout_context=False):
        label = norm(" ".join([info.get('text',''), info.get('aria',''), info.get('title',''),
                                info.get('value',''), info.get('name',''), info.get('id',''), info.get('cls','')]))
        if not label or info.get('disabled'):
            return -999
        cart_terms = ['add to cart','add to bag','ajouter au panier','السلة','cart','panier']
        if any(norm(w) in label for w in cart_terms):
            return -999
        score = 0
        if any(norm(w) in label for w in PRODUCT_ORDER_NOW_WORDS):
            score += 8
        if any(norm(w) in label for w in ORDER_WORDS):
            score += 10
        if any(x in label for x in ['buy-btn','order-btn','order-button','checkout-btn','submit-order','place-order','purchase-btn']):
            score += 8
        if info.get('type') == 'submit':
            score += 2
        if info.get('role') == 'button':
            score += 1
        if checkout_context:
            score += 3
        return score

    def _looks_like_direct_buy_control(self, btn):
        try:
            return self._action_score(self._control_meta(btn), checkout_context=False) >= 8
        except Exception:
            return False

    def _is_order_button(self, btn, checkout_context=False):
        try:
            return self._action_score(self._control_meta(btn), checkout_context=checkout_context) >= 8
        except Exception:
            return False

    def _find_best_order_control(self, scope, checkout_context=True):
        controls = scope.locator('button:visible, input[type=submit]:visible, input[type=button]:visible, [role=button]:visible, a:visible')
        best = None
        best_score = -999
        for i in range(min(controls.count(), 160)):
            c = controls.nth(i)
            try:
                info = self._control_meta(c)
                score = self._action_score(info, checkout_context=checkout_context)
                if score > best_score:
                    best_score, best = score, c
            except Exception:
                continue
        return best, best_score

    def save(self):
        if not self.report:
            messagebox.showinfo("Report", "No test results yet."); return
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                            initialfile="auto_order_test_report.csv")
        if not path: return
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(self.report[0].keys()))
            w.writeheader(); w.writerows(self.report)
        self.write(f"Report saved: {path}")

if __name__ == "__main__":
    root = tk.Tk()
    app = Tester(root)
    root.mainloop()
