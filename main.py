import json
import os
from datetime import datetime
from tkinter import *
from tkinter import ttk, messagebox, filedialog

try:
    from docx import Document
except ImportError:
    print("Установите python-docx: pip install python-docx")
    exit(1)


class ContractGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("Генератор дополнительных соглашений к контрактам")
        self.root.geometry("1200x850")
        self.root.resizable(True, True)

        # Пути
        self.base_dir = os.path.dirname(os.path.abspath(__file__))
        self.templates_dir = os.path.join(self.base_dir, "templates")
        self.data_dir = os.path.join(self.base_dir, "data")
        self.output_dir = os.path.join(self.base_dir, "output")
        self.create_directories()

        # Данные справочников
        self.sellers = []
        self.buyers = []
        self.agents = []
        self.contracts = []
        self.load_all_reference_data()

        # Текущие выбранные объекты
        self.current_seller = None
        self.current_buyer = None
        self.current_agent = None
        self.current_contract = None

        # Спецификации (без поля deadline)
        self.specifications = []

        # Интерфейс
        self.setup_ui()

    def create_directories(self):
        for d in [self.templates_dir, self.data_dir, self.output_dir]:
            os.makedirs(d, exist_ok=True)
        self.create_sample_data()

    def create_sample_data(self):
        sellers_sample = [
            {
                "id": "seller1",
                "name_ru": "HONGKONG UNICORP HOLDING LIMITED",
                "name_en": "HONGKONG UNICORP HOLDING LIMITED",
                "director_ru": "WEI JING",
                "director_en": "WEI JING",
                "director_genitive_ru": "WEI JING"
            },
            {
                "id": "seller2",
                "name_ru": "HEIHE SMART TRADE CO., LTD",
                "name_en": "HEIHE SMART TRADE CO., LTD",
                "director_ru": "WEI JING",
                "director_en": "WEI JING",
                "director_genitive_ru": "WEI JING"
            }
        ]
        self._save_json_if_not_exists(os.path.join(self.data_dir, "sellers.json"), sellers_sample)

        buyers_sample = [
            {
                "id": "buyer1",
                "name_ru": "Общество с ограниченной ответственностью «ОРИЕНТАЛЬ» (ООО «ОРИЕНТАЛЬ»)",
                "short_name_ru": "ООО «ОРИЕНТАЛЬ»",
                "name_en": "Limited Liability Company «ORIENTAL» (LLC «ORIENTAL»)",
                "director_ru": "Куличкова Галина Николаевна",
                "director_en": "Kulichkova Galina",
                "director_genitive_ru": "Куличковой Галины Николаевны"
            }
        ]
        self._save_json_if_not_exists(os.path.join(self.data_dir, "buyers.json"), buyers_sample)

        agents_sample = [
            {
                "id": "agent1",
                "name_ru": "Общество с ограниченной ответственностью «МЕЖДУНАРОДНЫЙ ФИНАНСОВЫЙ КОНСАЛТИНГ» (ООО «МФК»)",
                "name_en": "INTERNATIONAL FINANCIAL CONSULTING Limited Liability Company",
                "director_ru": "Генеральный директор Иванов И.И.",
                "director_en": "General Director Ivanov I.I.",
                "director_genitive_ru": "Генерального директора Иванова И.И.",
                "address_ru": "Россия, 620078, Свердловская область, г Екатеринбург, Вишневая ул., стр. 35, помещение 308",
                "address_en": "Russia, 620078, Sverdlovsk region, Yekaterinburg, Vishneva str., 35, room 308",
                "bank_ru": "УРАЛЬСКИЙ БАНК ПАО СБЕРБАНК г. Екатеринбург",
                "bank_en": "Ural Bank of Sberbank PJSC, Yekaterinburg",
                "bank_address_ru": "г. Екатеринбург, ул. Вишневая, 35",
                "bank_address_en": "Yekaterinburg, Vishneva str., 35",
                "account": "40702810016000038092",
                "corr_account": "30101810500000000674",
                "bik": "046577674",
                "swift": "SABRRUMM"
            },
            {
                "id": "agent2",
                "name_ru": "CHENGDU TALENT TECHNOLOGY CO., LTD",
                "name_en": "CHENGDU TALENT TECHNOLOGY CO., LTD",
                "director_ru": "Deng Yue Hui (邓跃辉)",
                "director_en": "Deng Yue Hui",
                "director_genitive_ru": "Deng Yue Hui (邓跃辉)",
                "address_ru": "NO28, Aegean Famers'Market, JiaoLong Industrial park, Shuangliu District, Chengdu, Sichuan",
                "address_en": "NO28, Aegean Famers'Market, JiaoLong Industrial park, Shuangliu District, Chengdu, Sichuan",
                "bank_ru": "HARBIN BANK CHENGDU BRANCH",
                "bank_en": "HARBIN BANK CHENGDU BRANCH",
                "bank_address_ru": "NO.199 MIDDLE TIANFU AVENUE, GAOXIN DISTRICT, PALM SPRING INTERNATIONAL CENTER, CHENGDU, SICHUAN PROVINCE, P.R. CHINA",
                "bank_address_en": "NO.199 MIDDLE TIANFU AVENUE, GAOXIN DISTRICT, PALM SPRING INTERNATIONAL CENTER, CHENGDU, SICHUAN PROVINCE, P.R. CHINA",
                "account": "18010000001920926",
                "corr_account": "",
                "bik": "",
                "swift": "HCCBCNBHCDB"
            }
        ]
        self._save_json_if_not_exists(os.path.join(self.data_dir, "agents.json"), agents_sample)

        contracts_sample = [
            {
                "id": "cnt1",
                "number": "HK-OR/220519",
                "date": "22.05.2019",
                "description": "контракту № HK-OR/220519 от 22.05.2019 года"
            },
            {
                "id": "cnt2",
                "number": "SMART-250929",
                "date": "29.09.2025",
                "description": "контракту № SMART-250929 от 29.09.2025 года"
            }
        ]
        self._save_json_if_not_exists(os.path.join(self.data_dir, "contracts.json"), contracts_sample)

    def _save_json_if_not_exists(self, path, data):
        if not os.path.exists(path):
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)

    def load_all_reference_data(self):
        try:
            with open(os.path.join(self.data_dir, "sellers.json"), 'r', encoding='utf-8') as f:
                self.sellers = json.load(f)
        except:
            self.sellers = []
        try:
            with open(os.path.join(self.data_dir, "buyers.json"), 'r', encoding='utf-8') as f:
                self.buyers = json.load(f)
        except:
            self.buyers = []
        try:
            with open(os.path.join(self.data_dir, "agents.json"), 'r', encoding='utf-8') as f:
                self.agents = json.load(f)
        except:
            self.agents = []
        try:
            with open(os.path.join(self.data_dir, "contracts.json"), 'r', encoding='utf-8') as f:
                self.contracts = json.load(f)
        except:
            self.contracts = []

    def setup_ui(self):
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=BOTH, expand=True, padx=10, pady=5)

        self.main_frame = Frame(self.notebook)
        self.spec_frame = Frame(self.notebook)
        self.data_frame = Frame(self.notebook)
        self.notebook.add(self.main_frame, text="Основные параметры")
        self.notebook.add(self.spec_frame, text="Спецификации")
        self.notebook.add(self.data_frame, text="Управление справочниками")

        self.setup_main_tab()
        self.setup_spec_tab()
        self.setup_data_tab()
        self.setup_control_buttons()

    def setup_main_tab(self):
        # Параметры соглашения
        params_frame = LabelFrame(self.main_frame, text="Параметры соглашения", font=("Arial", 10, "bold"))
        params_frame.pack(fill=X, padx=10, pady=10)

        Label(params_frame, text="Тип соглашения:").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.agreement_type = StringVar(value="double")
        type_combo = ttk.Combobox(params_frame, textvariable=self.agreement_type,
                                  values=["double", "triple"], state="readonly", width=15)
        type_combo.grid(row=0, column=1, sticky=W, padx=5, pady=5)

        self.type_label = Label(params_frame, text="(двойственное)", font=("Arial", 9, "italic"))
        self.type_label.grid(row=0, column=2, sticky=W, padx=5, pady=5)
        self.agreement_type.trace('w', self.update_type_label)

        Label(params_frame, text="Номер соглашения:").grid(row=1, column=0, sticky=W, padx=5, pady=5)
        self.agreement_number = Entry(params_frame, width=20)
        self.agreement_number.grid(row=1, column=1, sticky=W, padx=5, pady=5)

        Label(params_frame, text="Дата (ДД.ММ.ГГГГ):").grid(row=1, column=2, sticky=W, padx=5, pady=5)
        self.agreement_date = Entry(params_frame, width=20)
        self.agreement_date.insert(0, datetime.now().strftime("%d.%m.%Y"))
        self.agreement_date.grid(row=1, column=3, sticky=W, padx=5, pady=5)

        Label(params_frame, text="Общая сумма по соглашению:").grid(row=2, column=0, sticky=W, padx=5, pady=5)
        self.total_amount = Entry(params_frame, width=20)
        self.total_amount.grid(row=2, column=1, sticky=W, padx=5, pady=5)

        Label(params_frame, text="Валюта:").grid(row=2, column=2, sticky=W, padx=5, pady=5)
        self.currency = StringVar(value="рубли")
        ttk.Combobox(params_frame, textvariable=self.currency,
                     values=["рубли", "доллары", "юани"], state="readonly", width=10).grid(row=2, column=3, sticky=W, padx=5, pady=5)

        Label(params_frame, text="Курс конвертации:").grid(row=3, column=0, sticky=W, padx=5, pady=5)
        self.exchange_rate = Entry(params_frame, width=20)
        self.exchange_rate.grid(row=3, column=1, sticky=W, padx=5, pady=5)

        Label(params_frame, text="Срок оплаты до (ДД.ММ.ГГГГ):").grid(row=4, column=0, sticky=W, padx=5, pady=5)
        self.payment_deadline = Entry(params_frame, width=20)
        self.payment_deadline.grid(row=4, column=1, sticky=W, padx=5, pady=5)

        # ----- Продавец -----
        seller_frame = LabelFrame(self.main_frame, text="Продавец", font=("Arial", 10, "bold"))
        seller_frame.pack(fill=X, padx=10, pady=5)
        Label(seller_frame, text="Выберите продавца:").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.seller_combo = ttk.Combobox(seller_frame, state="readonly", width=50)
        self.seller_combo.grid(row=0, column=1, sticky=W, padx=5, pady=5)
        self.seller_info = Text(seller_frame, height=3, width=80, wrap=WORD)
        self.seller_info.grid(row=1, column=0, columnspan=2, padx=5, pady=5)

        # ----- Покупатель -----
        buyer_frame = LabelFrame(self.main_frame, text="Покупатель", font=("Arial", 10, "bold"))
        buyer_frame.pack(fill=X, padx=10, pady=5)
        Label(buyer_frame, text="Выберите покупателя:").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.buyer_combo = ttk.Combobox(buyer_frame, state="readonly", width=50)
        self.buyer_combo.grid(row=0, column=1, sticky=W, padx=5, pady=5)
        self.buyer_info = Text(buyer_frame, height=3, width=80, wrap=WORD)
        self.buyer_info.grid(row=1, column=0, columnspan=2, padx=5, pady=5)

        # ----- Агент (всегда виден) -----
        agent_frame = LabelFrame(self.main_frame, text="Агент (получатель платежа)", font=("Arial", 10, "bold"))
        agent_frame.pack(fill=X, padx=10, pady=5)
        Label(agent_frame, text="Выберите агента:").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.agent_combo = ttk.Combobox(agent_frame, state="readonly", width=50)
        self.agent_combo.grid(row=0, column=1, sticky=W, padx=5, pady=5)
        self.agent_info = Text(agent_frame, height=4, width=80, wrap=WORD)
        self.agent_info.grid(row=1, column=0, columnspan=2, padx=5, pady=5)

        # ----- Основной контракт -----
        contract_frame = LabelFrame(self.main_frame, text="Основной контракт", font=("Arial", 10, "bold"))
        contract_frame.pack(fill=X, padx=10, pady=5)
        Label(contract_frame, text="Выберите контракт:").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.contract_combo = ttk.Combobox(contract_frame, state="readonly", width=50)
        self.contract_combo.grid(row=0, column=1, sticky=W, padx=5, pady=5)
        self.contract_info = Text(contract_frame, height=3, width=80, wrap=WORD)
        self.contract_info.grid(row=1, column=0, columnspan=2, padx=5, pady=5)

        # Заполнение комбобоксов
        self.populate_combos()

        # События выбора
        self.seller_combo.bind('<<ComboboxSelected>>', self.on_seller_select)
        self.buyer_combo.bind('<<ComboboxSelected>>', self.on_buyer_select)
        self.agent_combo.bind('<<ComboboxSelected>>', self.on_agent_select)
        self.contract_combo.bind('<<ComboboxSelected>>', self.on_contract_select)

        # Выбираем первого по умолчанию, если есть
        if self.sellers:
            self.seller_combo.current(0)
            self.on_seller_select()
        if self.buyers:
            self.buyer_combo.current(0)
            self.on_buyer_select()
        if self.agents:
            self.agent_combo.current(0)
            self.on_agent_select()
        if self.contracts:
            self.contract_combo.current(0)
            self.on_contract_select()

        self.update_type_label()

    def populate_combos(self):
        self.seller_combo['values'] = [s['name_ru'] for s in self.sellers]
        self.buyer_combo['values'] = [b['name_ru'] for b in self.buyers]
        self.agent_combo['values'] = [a['name_ru'] for a in self.agents]
        self.contract_combo['values'] = [f"{c['number']} - {c['date']}" for c in self.contracts]

    def update_type_label(self, *args):
        self.type_label.config(text="(двойственное)" if self.agreement_type.get() == "double" else "(тройственное)")

    def on_seller_select(self, event=None):
        idx = self.seller_combo.current()
        if idx >= 0:
            self.current_seller = self.sellers[idx]
            self.seller_info.delete(1.0, END)
            self.seller_info.insert(END, f"Наименование (RU): {self.current_seller['name_ru']}\n")
            self.seller_info.insert(END, f"Наименование (EN): {self.current_seller['name_en']}\n")
            self.seller_info.insert(END, f"Директор (RU): {self.current_seller['director_ru']}\n")
            self.seller_info.insert(END, f"Директор (EN): {self.current_seller['director_en']}")

    def on_buyer_select(self, event=None):
        idx = self.buyer_combo.current()
        if idx >= 0:
            self.current_buyer = self.buyers[idx]
            self.buyer_info.delete(1.0, END)
            self.buyer_info.insert(END, f"Наименование (RU): {self.current_buyer['name_ru']}\n")
            self.buyer_info.insert(END, f"Наименование (EN): {self.current_buyer['name_en']}\n")
            self.buyer_info.insert(END, f"Директор (RU): {self.current_buyer['director_ru']}\n")
            self.buyer_info.insert(END, f"Директор (EN): {self.current_buyer['director_en']}")

    def on_agent_select(self, event=None):
        idx = self.agent_combo.current()
        if idx >= 0:
            self.current_agent = self.agents[idx]
            self.agent_info.delete(1.0, END)
            self.agent_info.insert(END, f"Наименование (RU): {self.current_agent['name_ru']}\n")
            self.agent_info.insert(END, f"Наименование (EN): {self.current_agent['name_en']}\n")
            self.agent_info.insert(END, f"Директор (RU): {self.current_agent.get('director_ru', '')}\n")
            self.agent_info.insert(END, f"Адрес (RU): {self.current_agent.get('address_ru', '')}\n")
            self.agent_info.insert(END, f"Банк (RU): {self.current_agent.get('bank_ru', '')}\n")
            self.agent_info.insert(END, f"Адрес банка: {self.current_agent.get('bank_address_ru', '')}\n")
            self.agent_info.insert(END, f"Счет: {self.current_agent.get('account', '')}\n")
            self.agent_info.insert(END, f"Корр. счет: {self.current_agent.get('corr_account', '')}\n")
            self.agent_info.insert(END, f"БИК: {self.current_agent.get('bik', '')}\n")
            self.agent_info.insert(END, f"SWIFT: {self.current_agent.get('swift', '')}")

    def on_contract_select(self, event=None):
        idx = self.contract_combo.current()
        if idx >= 0:
            self.current_contract = self.contracts[idx]
            self.contract_info.delete(1.0, END)
            self.contract_info.insert(END, self.current_contract.get('description', ''))

    # ---------- Работа со спецификациями (без срока оплаты) ----------
    def setup_spec_tab(self):
        btn_frame = Frame(self.spec_frame)
        btn_frame.pack(fill=X, padx=10, pady=5)
        Button(btn_frame, text="+ Добавить спецификацию", command=self.add_specification, bg="#90EE90").pack(side=LEFT, padx=5)
        Button(btn_frame, text="- Удалить выбранную", command=self.delete_specification, bg="#FFB6C1").pack(side=LEFT, padx=5)

        self.spec_tree = ttk.Treeview(self.spec_frame, columns=("number", "date", "amount", "currency"), show="headings", height=10)
        self.spec_tree.heading("number", text="Номер")
        self.spec_tree.heading("date", text="Дата")
        self.spec_tree.heading("amount", text="Сумма")
        self.spec_tree.heading("currency", text="Валюта")
        for col in self.spec_tree['columns']:
            self.spec_tree.column(col, width=150)
        self.spec_tree.pack(fill=BOTH, expand=True, padx=10, pady=10)
        self.spec_tree.bind("<Double-1>", self.edit_specification)

    def add_specification(self):
        dialog = Toplevel(self.root)
        dialog.title("Добавление спецификации")
        dialog.geometry("400x350")
        dialog.transient(self.root)
        dialog.grab_set()

        Label(dialog, text="Номер спецификации:").pack(pady=5)
        number_entry = Entry(dialog, width=30)
        number_entry.pack(pady=5)

        Label(dialog, text="Дата (ДД.ММ.ГГГГ):").pack(pady=5)
        date_entry = Entry(dialog, width=30)
        date_entry.insert(0, datetime.now().strftime("%d.%m.%Y"))
        date_entry.pack(pady=5)

        Label(dialog, text="Сумма:").pack(pady=5)
        amount_entry = Entry(dialog, width=30)
        amount_entry.pack(pady=5)

        Label(dialog, text="Валюта:").pack(pady=5)
        currency_var = StringVar(value="доллары")
        ttk.Combobox(dialog, textvariable=currency_var, values=["доллары", "рубли", "юани"], state="readonly", width=27).pack(pady=5)

        def save():
            if not all([number_entry.get(), date_entry.get(), amount_entry.get()]):
                messagebox.showwarning("Ошибка", "Заполните все поля")
                return
            try:
                amt = float(amount_entry.get().replace(',', '.'))
                amt_str = f"{amt:,.2f}".replace(",", " ").replace(".", ",")
            except:
                amt_str = amount_entry.get()
            self.specifications.append({
                "number": number_entry.get().strip(),
                "date": date_entry.get().strip(),
                "amount": amt_str,
                "amount_raw": amount_entry.get(),
                "currency": currency_var.get()
            })
            self.update_spec_table()
            dialog.destroy()

        Button(dialog, text="Сохранить", command=save, bg="#90EE90").pack(pady=20)

    def delete_specification(self):
        selected = self.spec_tree.selection()
        if not selected:
            messagebox.showwarning("Предупреждение", "Выберите спецификацию")
            return
        idx = self.spec_tree.index(selected[0])
        del self.specifications[idx]
        self.update_spec_table()

    def edit_specification(self, event):
        selected = self.spec_tree.selection()
        if not selected:
            return
        idx = self.spec_tree.index(selected[0])
        spec = self.specifications[idx]
        dialog = Toplevel(self.root)
        dialog.title("Редактирование спецификации")
        dialog.geometry("400x350")
        dialog.transient(self.root)
        dialog.grab_set()

        Label(dialog, text="Номер:").pack()
        num_ent = Entry(dialog, width=30)
        num_ent.insert(0, spec['number'])
        num_ent.pack()

        Label(dialog, text="Дата:").pack()
        date_ent = Entry(dialog, width=30)
        date_ent.insert(0, spec['date'])
        date_ent.pack()

        Label(dialog, text="Сумма:").pack()
        amt_ent = Entry(dialog, width=30)
        amt_ent.insert(0, spec.get('amount_raw', spec['amount']))
        amt_ent.pack()

        Label(dialog, text="Валюта:").pack()
        curr_var = StringVar(value=spec['currency'])
        ttk.Combobox(dialog, textvariable=curr_var, values=["доллары", "рубли", "юани"], state="readonly").pack()

        def save_edit():
            try:
                amt_f = float(amt_ent.get().replace(',', '.'))
                amt_str = f"{amt_f:,.2f}".replace(",", " ").replace(".", ",")
            except:
                amt_str = amt_ent.get()
            self.specifications[idx] = {
                "number": num_ent.get().strip(),
                "date": date_ent.get().strip(),
                "amount": amt_str,
                "amount_raw": amt_ent.get(),
                "currency": curr_var.get()
            }
            self.update_spec_table()
            dialog.destroy()

        Button(dialog, text="Сохранить", command=save_edit, bg="#90EE90").pack(pady=20)

    def update_spec_table(self):
        for row in self.spec_tree.get_children():
            self.spec_tree.delete(row)
        for s in self.specifications:
            self.spec_tree.insert("", END, values=(s['number'], s['date'], s['amount'], s['currency']))

    # ---------- Управление данными ----------
    def setup_data_tab(self):
        Label(self.data_frame, text="Редактирование справочников (JSON)", font=("Arial", 12, "bold")).pack(pady=10)
        btn_frame = Frame(self.data_frame)
        btn_frame.pack(pady=20)
        Button(btn_frame, text="Продавцы (sellers.json)", command=lambda: self.edit_json("sellers.json"), width=30).pack(pady=5)
        Button(btn_frame, text="Покупатели (buyers.json)", command=lambda: self.edit_json("buyers.json"), width=30).pack(pady=5)
        Button(btn_frame, text="Агенты (agents.json)", command=lambda: self.edit_json("agents.json"), width=30).pack(pady=5)
        Button(btn_frame, text="Контракты (contracts.json)", command=lambda: self.edit_json("contracts.json"), width=30).pack(pady=5)
        Button(self.data_frame, text="🔄 Перезагрузить данные", command=self.reload_data, bg="#FFD700", width=30).pack(pady=20)

    def edit_json(self, filename):
        path = os.path.join(self.data_dir, filename)
        if os.path.exists(path):
            os.system(f'notepad.exe "{path}"')
        else:
            messagebox.showerror("Ошибка", f"Файл {filename} не найден")

    def reload_data(self):
        self.load_all_reference_data()
        self.populate_combos()
        if self.sellers:
            self.seller_combo.current(0)
            self.on_seller_select()
        if self.buyers:
            self.buyer_combo.current(0)
            self.on_buyer_select()
        if self.agents:
            self.agent_combo.current(0)
            self.on_agent_select()
        if self.contracts:
            self.contract_combo.current(0)
            self.on_contract_select()
        messagebox.showinfo("Успех", "Данные перезагружены")

    # ---------- Генерация документа ----------
    def setup_control_buttons(self):
        btn_frame = Frame(self.root)
        btn_frame.pack(fill=X, padx=10, pady=10)
        Button(btn_frame, text="📄 Предпросмотр", command=self.preview_document, bg="#87CEEB").pack(side=LEFT, padx=5)
        Button(btn_frame, text="💾 Сгенерировать и сохранить", command=self.generate_document, bg="#90EE90", width=25).pack(side=LEFT, padx=5)
        Button(btn_frame, text="Выход", command=self.root.quit, bg="#FFB6C1").pack(side=RIGHT, padx=5)

    def format_currency_word(self, currency, amount_str):
        try:
            amt = float(amount_str.replace(' ', '').replace(',', '.'))
        except:
            return currency
        if currency == "рубли":
            if amt % 10 == 1 and amt % 100 != 11:
                return "рубль"
            elif amt % 10 in [2,3,4] and amt % 100 not in [12,13,14]:
                return "рубля"
            else:
                return "рублей"
        elif currency == "доллары":
            if amt % 10 == 1 and amt % 100 != 11:
                return "доллар"
            elif amt % 10 in [2,3,4] and amt % 100 not in [12,13,14]:
                return "доллара"
            else:
                return "долларов"
        elif currency == "юани":
            if amt % 10 == 1 and amt % 100 != 11:
                return "китайский юань"
            elif amt % 10 in [2,3,4] and amt % 100 not in [12,13,14]:
                return "китайских юаня"
            else:
                return "китайских юаней"
        return currency

    def format_specifications_list(self):
        """Возвращает строку с перечислением спецификаций (без указания сроков).
           Для одной спецификации сумма не показывается, для нескольких - показывается."""
        if not self.specifications:
            return ""
        if len(self.specifications) == 1:
            s = self.specifications[0]
            return f"спецификации № {s['number']} от {s['date']}"
        else:
            parts = []
            for s in self.specifications:
                curr_word = self.format_currency_word(s['currency'], s['amount'])
                parts.append(f"спецификации № {s['number']} от {s['date']} ({s['amount']} {curr_word})")
            if len(parts) == 1:
                return parts[0]
            else:
                return ", ".join(parts[:-1]) + " и " + parts[-1]

    def preview_document(self):
        temp_path = os.path.join(self.output_dir, "_temp_preview.docx")
        try:
            self.generate_document_to_file(temp_path, show_message=False)
            os.system(f'start winword "{temp_path}"')
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def generate_document(self):
        if not self.agreement_number.get().strip() or not self.total_amount.get().strip():
            messagebox.showerror("Ошибка", "Заполните номер соглашения и общую сумму")
            return
        if not self.specifications:
            messagebox.showerror("Ошибка", "Добавьте хотя бы одну спецификацию")
            return
        if not self.current_seller or not self.current_buyer or not self.current_contract:
            messagebox.showerror("Ошибка", "Выберите продавца, покупателя и контракт")
            return
        if not self.current_agent:
            messagebox.showerror("Ошибка", "Выберите агента (получателя платежа)")
            return
        payment_deadline = self.payment_deadline.get().strip()
        if not payment_deadline:
            messagebox.showerror("Ошибка", "Введите срок оплаты")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word documents", "*.docx")],
            initialdir=self.output_dir,
            initialfile=f"Дополнительное соглашение №{self.agreement_number.get()} от {self.agreement_date.get()}.docx"
        )
        if save_path:
            try:
                self.generate_document_to_file(save_path, show_message=True)
            except Exception as e:
                messagebox.showerror("Ошибка", str(e))

    def generate_document_to_file(self, output_path, show_message=True):
        template_name = "double_template.docx" if self.agreement_type.get() == "double" else "triple_template.docx"
        template_path = os.path.join(self.templates_dir, template_name)
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"Шаблон {template_name} не найден в папке {self.templates_dir}")

        doc = Document(template_path)

        # Формирование списка спецификаций
        spec_list = self.format_specifications_list()
        if not spec_list:
            raise ValueError("Добавьте хотя бы одну спецификацию")

        # Общая сумма
        try:
            amt_float = float(self.total_amount.get().replace(',', '.'))
            amt_formatted = f"{amt_float:,.2f}".replace(",", " ").replace(".", ",")
        except:
            amt_formatted = self.total_amount.get()
        currency_word = self.format_currency_word(self.currency.get(), amt_formatted)
        currency_code = {"рубли": "RUB", "доллары": "USD", "юани": "RMB"}.get(self.currency.get(), self.currency.get())

        # Срок оплаты
        payment_deadline = self.payment_deadline.get().strip()
        if not payment_deadline:
            raise ValueError("Введите срок оплаты")

        # Базовые замены
        replacements = {
            "{{AGREEMENT_NUMBER}}": self.agreement_number.get().strip(),
            "{{AGREEMENT_DATE}}": self.agreement_date.get().strip(),
            "{{CONTRACT_NUMBER}}": self.current_contract["number"],
            "{{CONTRACT_DATE}}": self.current_contract["date"],
            "{{CONTRACT_DESCRIPTION}}": self.current_contract["description"],
            "{{SPECIFICATIONS_LIST}}": spec_list,
            "{{AMOUNT}}": amt_formatted,
            "{{CURRENCY_RU}}": currency_word,
            "{{CURRENCY_EN}}": self.currency.get(),
            "{{PAYMENT_DEADLINE}}": payment_deadline,
            "{{EXCHANGE_RATE}}": self.exchange_rate.get().strip(),
            "{{SELLER_NAME_RU}}": self.current_seller["name_ru"],
            "{{SELLER_NAME_EN}}": self.current_seller["name_en"],
            "{{SELLER_DIRECTOR_RU}}": self.current_seller["director_ru"],
            "{{SELLER_DIRECTOR_EN}}": self.current_seller["director_en"],
            "{{SELLER_DIRECTOR_GENITIVE_RU}}": self.current_seller.get("director_genitive_ru", self.current_seller.get("director_ru", "")),
            "{{BUYER_SHORT_NAME_RU}}": self.current_buyer.get("short_name_ru", self.current_buyer.get("name_ru", "")),
            "{{BUYER_NAME_RU}}": self.current_buyer["name_ru"],
            "{{BUYER_NAME_EN}}": self.current_buyer["name_en"],
            "{{BUYER_DIRECTOR_RU}}": self.current_buyer["director_ru"],
            "{{BUYER_DIRECTOR_EN}}": self.current_buyer["director_en"],
            "{{BUYER_DIRECTOR_GENITIVE_RU}}": self.current_buyer.get("director_genitive_ru", self.current_buyer.get("director_ru", "")),
            "{{AGENT_NAME_RU}}": self.current_agent.get("name_ru", ""),
            "{{AGENT_NAME_EN}}": self.current_agent.get("name_en", ""),
            "{{AGENT_DIRECTOR_RU}}": self.current_agent.get("director_ru", ""),
            "{{AGENT_DIRECTOR_EN}}": self.current_agent.get("director_en", ""),
            "{{AGENT_DIRECTOR_GENITIVE_RU}}": self.current_agent.get("director_genitive_ru", self.current_agent.get("director_ru", "")),
            "{{AGENT_ADDRESS_RU}}": self.current_agent.get("address_ru", ""),
            "{{AGENT_ADDRESS_EN}}": self.current_agent.get("address_en", ""),
            "{{AGENT_BANK_RU}}": self.current_agent.get("bank_ru", ""),
            "{{AGENT_BANK_EN}}": self.current_agent.get("bank_en", ""),
            "{{AGENT_BANK_ADDRESS_RU}}": self.current_agent.get("bank_address_ru", ""),
            "{{AGENT_BANK_ADDRESS_EN}}": self.current_agent.get("bank_address_en", ""),
            "{{AGENT_ACCOUNT}}": self.current_agent.get("account", ""),
            "{{AGENT_CORR_ACCOUNT}}": self.current_agent.get("corr_account", ""),
            "{{AGENT_SWIFT}}": self.current_agent.get("swift", ""),
            "{{AGENT_BIK}}": self.current_agent.get("bik", "")
        }

        for para in doc.paragraphs:
            self.replace_in_paragraph(para, replacements)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        self.replace_in_paragraph(para, replacements)

        doc.save(output_path)
        if show_message:
            messagebox.showinfo("Успех", f"Документ сохранён:\n{output_path}")

    def replace_in_paragraph(self, paragraph, replacements):
        for key, val in replacements.items():
            if key in paragraph.text:
                replaced = False
                for run in paragraph.runs:
                    if key in run.text:
                        run.text = run.text.replace(key, str(val))
                        replaced = True
                if not replaced and key in paragraph.text:
                    paragraph.text = paragraph.text.replace(key, str(val))


def main():
    root = Tk()
    app = ContractGenerator(root)
    root.mainloop()


if __name__ == "__main__":
    main()