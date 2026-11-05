import paramiko
import openpyxl
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from datetime import datetime


class DeviceSelector(tk.Toplevel):
    def __init__(self, parent, devices):
        super().__init__(parent)
        self.title("Выбор устройств")
        self.geometry("600x400")
        self.resizable(True, True)

        # Цветовая палитра
        self.bg_color = "#f5f5f5"
        self.main_color = "#4a6fa5"
        self.secondary_color = "#6c8fc7"
        self.text_color = "#333333"
        self.highlight_color = "#e1e8f0"

        self.configure(bg=self.bg_color)

        self.devices = devices
        self.selected_devices = []
        self.check_vars = []

        self.create_widgets()

    def create_widgets(self):
        """Создание элементов интерфейса окна выбора"""
        main_frame = tk.Frame(self, bg=self.bg_color, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Заголовок
        title_label = tk.Label(
            main_frame,
            text="Выберите устройства для работы",
            font=('Arial', 12, 'bold'),
            bg=self.bg_color,
            fg=self.main_color
        )
        title_label.pack(pady=(0, 10))

        # Фрейм для таблицы с чекбоксами
        tree_frame = tk.Frame(main_frame, bg=self.bg_color)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        # Холст и полоса прокрутки
        canvas = tk.Canvas(tree_frame, bg=self.bg_color, highlightthickness=0)
        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=self.bg_color)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # Добавление устройств с чекбоксами
        for device in self.devices:
            var = tk.BooleanVar()
            self.check_vars.append((var, device))

            chk = tk.Checkbutton(
                scrollable_frame,
                text=f"{device.get('name', '')} ({device.get('ip', '')})",
                variable=var,
                bg=self.bg_color,
                activebackground=self.bg_color,
                font=('Arial', 10)
            )
            chk.pack(anchor=tk.W, padx=5, pady=2)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Кнопки
        button_frame = tk.Frame(main_frame, bg=self.bg_color, pady=10)
        button_frame.pack(fill=tk.X)

        select_all_btn = tk.Button(
            button_frame,
            text="Выбрать все",
            command=self.select_all,
            bg=self.secondary_color,
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#5a8fca"
        )
        select_all_btn.pack(side=tk.LEFT, padx=5)

        deselect_all_btn = tk.Button(
            button_frame,
            text="Снять выделение",
            command=self.deselect_all,
            bg=self.secondary_color,
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#5a8fca"
        )
        deselect_all_btn.pack(side=tk.LEFT, padx=5)

        confirm_btn = tk.Button(
            button_frame,
            text="Подтвердить выбор",
            command=self.confirm_selection,
            bg=self.main_color,
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10, 'bold'),
            activebackground="#5b7ebd"
        )
        confirm_btn.pack(side=tk.RIGHT, padx=5)

    def select_all(self):
        """Выделить все устройства"""
        for var, _ in self.check_vars:
            var.set(True)

    def deselect_all(self):
        """Снять выделение со всех устройств"""
        for var, _ in self.check_vars:
            var.set(False)

    def confirm_selection(self):
        """Подтвердить выбор устройств"""
        self.selected_devices = []
        for var, device in self.check_vars:
            if var.get():
                self.selected_devices.append(device)
        self.destroy()


class DeviceManagerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PRP_Bonding переключатель v1.1")
        self.root.geometry("600x600")
        self.root.resizable(True, True)

        # Цветовая палитра
        self.bg_color = "#f5f5f5"
        self.main_color = "#4a6fa5"
        self.secondary_color = "#6c8fc7"
        self.text_color = "#333333"
        self.highlight_color = "#e1e8f0"
        self.log_bg = "#000000"  # Черный фон для лога
        self.log_fg = "#ffffff"  # Белый текст для лога

        # Настройка стилей
        self.style = ttk.Style()
        self.style.configure('TFrame', background=self.bg_color)
        self.style.configure('TLabel', background=self.bg_color, foreground=self.text_color, font=('Arial', 10))
        self.style.configure('TButton', font=('Arial', 10), padding=5)
        self.style.configure('Treeview', font=('Arial', 9), rowheight=25)
        self.style.map('TButton', background=[('active', self.secondary_color)])

        # Переменные
        self.file_path = tk.StringVar()
        self.devices = []
        self.selected_devices = []
        self.success_count = 0  # Счетчик успешных операций

        # Создание интерфейса
        self.create_widgets()

    def create_widgets(self):
        """Создание всех элементов интерфейса"""
        # Основной фрейм
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Верхняя панель (выбор файла)
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(0, 10))

        file_label = ttk.Label(top_frame, text="Файл устройств (XLSX):")
        file_label.pack(side=tk.LEFT, padx=(0, 5))

        file_entry = ttk.Entry(top_frame, textvariable=self.file_path, width=50)
        file_entry.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 5))

        browse_btn = ttk.Button(top_frame, text="Обзор...", command=self.browse_file)
        browse_btn.pack(side=tk.LEFT)

        # Средняя панель (лог операций)
        log_frame = ttk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True)

        log_label = ttk.Label(log_frame, text="Операционный лог:", font=('Arial', 10, 'bold'))
        log_label.pack(anchor=tk.W)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            wrap=tk.WORD,
            width=80,
            height=20,
            font=('Arial', 9),
            bg=self.log_bg,
            fg=self.log_fg,
            padx=10,
            pady=10
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # Нижняя панель (кнопки управления)
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=(10, 0))

        # Кнопки для PRP
        prp_frame = ttk.Frame(button_frame)
        prp_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        prp_label = ttk.Label(prp_frame, text="PRP:", font=('Arial', 10, 'bold'))
        prp_label.pack(anchor=tk.W)

        create_prp_btn = tk.Button(
            prp_frame,
            text="Создать файл PRP",
            command=self.create_prp_files,
            bg="#4CAF50",  # Зеленый
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#66BB6A"  # Светло-зеленый при наведении
        )
        create_prp_btn.pack(fill=tk.X, pady=2)

        activate_prp_btn = tk.Button(
            prp_frame,
            text="Активировать PRP",
            command=self.activate_prp,
            bg="#2196F3",  # Синий
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#42A5F5"  # Светло-синий при наведении
        )
        activate_prp_btn.pack(fill=tk.X, pady=2)

        # Кнопки для BOND
        bond_frame = ttk.Frame(button_frame)
        bond_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        bond_label = ttk.Label(bond_frame, text="BOND:", font=('Arial', 10, 'bold'))
        bond_label.pack(anchor=tk.W)

        create_bond_btn = tk.Button(
            bond_frame,
            text="Создать файл BOND",
            command=self.create_bond_files,
            bg="#4CAF50",  # Зеленый
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#66BB6A"  # Светло-зеленый при наведении
        )
        create_bond_btn.pack(fill=tk.X, pady=2)

        activate_bond_btn = tk.Button(
            bond_frame,
            text="Активировать BOND",
            command=self.activate_bond,
            bg="#2196F3",  # Синий
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#42A5F5"  # Светло-синий при наведении
        )
        activate_bond_btn.pack(fill=tk.X, pady=2)

        # Другие кнопки
        util_frame = ttk.Frame(button_frame)
        util_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        check_btn = tk.Button(
            util_frame,
            text="Проверить настройки",
            command=self.check_settings,
            bg="#00ACC1",  # Бирюзовый
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#26C6DA"  # Светло-бирюзовый при наведении
        )
        check_btn.pack(fill=tk.X, pady=2)

        reboot_btn = tk.Button(
            util_frame,
            text="Перезагрузить",
            command=self.reboot_devices,
            bg="#AB47BC",  # Фиолетовый
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#BA68C8"  # Светло-фиолетовый при наведении
        )
        reboot_btn.pack(fill=tk.X, pady=2)

        clear_log_btn = tk.Button(
            util_frame,
            text="Очистить лог",
            command=self.clear_log,
            bg="#607D8B",  # Серый
            fg="white",
            bd=0,
            padx=15,
            pady=5,
            font=('Arial', 10),
            activebackground="#78909C"  # Светло-серый при наведении
        )
        clear_log_btn.pack(fill=tk.X, pady=2)

    def browse_file(self):
        """Открытие диалога выбора файла"""
        file = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if file:
            self.file_path.set(file)
            self.load_devices()

    def load_devices(self):
        """Загрузка устройств из XLSX файла"""
        file_path = self.file_path.get()
        if not file_path:
            messagebox.showerror("Ошибка", "Укажите путь к файлу устройств")
            return

        try:
            workbook = openpyxl.load_workbook(file_path)
            sheet = workbook.active

            # Очищаем предыдущий список
            self.devices = []

            # Читаем данные из файла
            headers = [cell.value for cell in sheet[1]]

            for row in sheet.iter_rows(min_row=2, values_only=True):
                device = {}
                for i, header in enumerate(headers):
                    if header and i < len(row):
                        device[header.lower()] = row[i]

                if 'name' in device and 'ip' in device and 'login' in device and 'password' in device:
                    self.devices.append(device)

            self.log_message(f"Загружено {len(self.devices)} устройств из файла {file_path}")

            # Открываем окно выбора устройств
            self.open_device_selector()

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось загрузить файл устройств: {str(e)}")
            self.log_message(f"Ошибка загрузки файла устройств: {str(e)}", error=True)

    def open_device_selector(self):
        """Открытие окна выбора устройств"""
        if not self.devices:
            messagebox.showwarning("Предупреждение", "Нет устройств для выбора")
            return

        selector = DeviceSelector(self.root, self.devices)
        self.root.wait_window(selector)
        self.selected_devices = selector.selected_devices

        if self.selected_devices:
            self.log_message(f"Выбрано {len(self.selected_devices)} устройств для работы")
        else:
            self.log_message("Не выбрано ни одного устройства", warning=True)

    def log_message(self, message, error=False, warning=False, success=False, settings=False, summary=False):
        """Добавление сообщения в лог"""
        timestamp = datetime.now().strftime("%H:%M:%S")

        self.log_text.configure(state='normal')

        if error:
            self.log_text.insert(tk.END, f"[{timestamp}] [ОШИБКА]: {message}\n", 'error')
        elif warning:
            self.log_text.insert(tk.END, f"[{timestamp}] [ВНИМАНИЕ]: {message}\n", 'warning')
        elif success:
            self.log_text.insert(tk.END, f"[{timestamp}] [ГОТОВО]:{message}\n", 'success')
        elif settings:
            self.log_text.insert(tk.END, f"[{timestamp}] [КОНФИГ]:{message}\n", 'settings')
        elif summary:
            self.log_text.insert(tk.END, f"[{timestamp}] [РЕЗУЛЬТАТ]:{message}\n", 'summary')
        else:
            self.log_text.insert(tk.END, f"[{timestamp}] [ИНФО]:{message}\n", 'info')

        self.log_text.see(tk.END)
        self.log_text.configure(state='disabled')
        self.log_text.update()

    def clear_log(self):
        """Очистка лога операций"""
        self.log_text.configure(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state='disabled')

    def create_ssh_connection(self, device):
        """Создание SSH соединения с устройством"""
        try:
            ssh = paramiko.SSHClient()
            ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
            ssh.connect(
                hostname=device['ip'],
                username=device['login'],
                password=device['password'],
                timeout=10
            )
            return ssh
        except Exception as e:
            self.log_message(f"Не удалось подключиться к устройству {device['name']} ({device['ip']}): {str(e)}",
                             error=True)
            return None

    def execute_ssh_command(self, ssh, command):
        """Выполнение команды по SSH"""
        try:
            stdin, stdout, stderr = ssh.exec_command(command)
            output = stdout.read().decode().strip()
            error = stderr.read().decode().strip()

            if error:
                self.log_message(f"Ошибка выполнения команды: {error}", error=True)
                return False, error
            return True, output
        except Exception as e:
            self.log_message(f"Ошибка выполнения команды: {str(e)}", error=True)
            return False, str(e)

    def create_prp_files(self):
        """Функция 1: Создание файлов PRP"""
        if not self.selected_devices:
            messagebox.showwarning("Предупреждение", "Не выбраны устройства для обработки")
            return

        self.success_count = 0  # Сброс счетчика успешных операций

        for device in self.selected_devices:
            try:
                ip = device['ip']
                # Вычисляем IP для второго интерфейса (третий октет +10)
                ip_parts = ip.split('.')
                ip_parts[2] = str(int(ip_parts[2]) + 10)
                ip_b = '.'.join(ip_parts)

                # Подключаемся к устройству по SSH
                ssh = self.create_ssh_connection(device)
                if not ssh:
                    continue

                self.log_message(f"Обработка устройства {device['name']} ({ip}) - создание PRP файла")

                # Проверяем и удаляем существующий файл
                sftp = ssh.open_sftp()
                remote_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg_PRP.xml"

                try:
                    sftp.stat(remote_path)
                    sftp.remove(remote_path)
                    self.log_message(f"Удален существующий файл ncfg_PRP.xml на устройстве {device['name']}")
                except FileNotFoundError:
                    pass
                except Exception as e:
                    self.log_message(f"Ошибка при удалении файла ncfg_PRP.xml: {str(e)}", error=True)
                    continue

                # Создаем содержимое файла
                prp_content = f"""<config netplan="false" version="3">
 <ifaces>
  <if id="1" name="enP1p1s0f0" netmask="255.255.248.0" address="{ip}"/>
  <if id="2" name="enP1p1s0f1" netmask="255.255.248.0" address="{ip_b}"/>
  <if id="3" name="eth0" netmask="255.255.255.0" address="192.168.111.1"/>
  <if id="4" name="eth1" netmask="255.255.255.0" address="192.168.222.1"/>
 </ifaces>
 <prp>
  <pr id="7" eth1="1" name="prp0" eth2="2" netmask="255.255.248.0" address="{ip}"/>
 </prp>
 <dns>
  <dns_en id="6" ip_dns="8.8.8.8"/>
 </dns>
 <default_gateway>
  <def id="5" via="172.16.1.153" metric="100"/>
 </default_gateway>
</config>"""

                # Создаем новый файл
                try:
                    with sftp.file(remote_path, 'w') as remote_file:
                        remote_file.write(prp_content)

                    self.log_message(f"Файл ncfg_PRP.xml успешно создан на устройстве {device['name']}", success=True)
                    self.success_count += 1
                except Exception as e:
                    self.log_message(f"Ошибка при создании файла ncfg_PRP.xml: {str(e)}", error=True)

                sftp.close()
                ssh.close()

            except Exception as e:
                self.log_message(f"Ошибка при обработке устройства {device['name']}: {str(e)}", error=True)
                continue

        # Добавляем отчет о выполнении операции
        self.log_message(
            f"Операция завершена: успешно обработано {self.success_count} из {len(self.selected_devices)} устройств",
            summary=True)

    def create_bond_files(self):
        """Функция 2: Создание файлов BOND"""
        if not self.selected_devices:
            messagebox.showwarning("Предупреждение", "Не выбраны устройства для обработки")
            return

        self.success_count = 0  # Сброс счетчика успешных операций

        for device in self.selected_devices:
            try:
                ip = device['ip']
                # Вычисляем IP для второго интерфейса (третий октет +10)
                ip_parts = ip.split('.')
                ip_parts[1] = str(int(ip_parts[1]) - 1)
               # ip_parts[2] = str(int(ip_parts[2]) + 10)
                ip_b = '.'.join(ip_parts)

                # Подключаемся к устройству по SSH
                ssh = self.create_ssh_connection(device)
                if not ssh:
                    continue

                self.log_message(f"Обработка устройства {device['name']} ({ip}) - создание BOND файла")

                # Проверяем и удаляем существующий файл
                sftp = ssh.open_sftp()
                remote_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg_BOND.xml"

                try:
                    sftp.stat(remote_path)
                    sftp.remove(remote_path)
                    self.log_message(f"Удален существующий файл ncfg_BOND.xml на устройстве {device['name']}")
                except FileNotFoundError:
                    pass
                except Exception as e:
                    self.log_message(f"Ошибка при удалении файла ncfg_BOND.xml: {str(e)}", error=True)
                    continue

                # Создаем содержимое файла
                bond_content = f"""<config netplan="false" version="3">
  <ifaces>
    <if id="1" name="enP1p1s0f0" netmask="255.255.0.0" address="{ip}" />
    <if id="2" name="enP1p1s0f1" netmask="255.255.0.0" address="{ip_b}" />
    <if id="3" name="eth0" netmask="255.255.255.0" address="192.168.111.1" />
    <if id="4" name="eth1" netmask="255.255.255.0" address="192.168.222.1" />
  </ifaces>
  <dns>
    <dns_en id="6" ip_dns="8.8.8.8" />
  </dns>
  <default_gateway>
    <def id="5" via="172.16.1.153" metric="100" />
  </default_gateway>
  <bonding>
    <bn eth1="1" eth2="2" mii="500" promisc="" mode="1" netmask="255.255.0.0" name="prp0" id="7" arpip="0.0.0.0" arpt="0" address="{ip}" />
  </bonding>
</config>"""

                # Создаем новый файл
                try:
                    with sftp.file(remote_path, 'w') as remote_file:
                        remote_file.write(bond_content)

                    self.log_message(f"Файл ncfg_BOND.xml успешно создан на устройстве {device['name']}", success=True)
                    self.success_count += 1
                except Exception as e:
                    self.log_message(f"Ошибка при создании файла ncfg_BOND.xml: {str(e)}", error=True)

                sftp.close()
                ssh.close()

            except Exception as e:
                self.log_message(f"Ошибка при обработке устройства {device['name']}: {str(e)}", error=True)
                continue

        # Добавляем отчет о выполнении операции
        self.log_message(
            f"Операция завершена: успешно обработано {self.success_count} из {len(self.selected_devices)} устройств",
            summary=True)

    def activate_prp(self):
        """Функция 3: Активация PRP"""
        if not self.selected_devices:
            messagebox.showwarning("Предупреждение", "Не выбраны устройства для обработки")
            return

        self.success_count = 0  # Сброс счетчика успешных операций

        for device in self.selected_devices:
            try:
                # Подключаемся к устройству по SSH
                ssh = self.create_ssh_connection(device)
                if not ssh:
                    continue

                self.log_message(f"Активация PRP на устройстве {device['name']} ({device['ip']})")

                sftp = ssh.open_sftp()
                prp_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg_PRP.xml"
                orig_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg_ORIG.xml"
                cfg_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg.xml"

                # Проверяем наличие файла PRP
                try:
                    with sftp.file(prp_path, 'r') as prp_file:
                        prp_content = prp_file.read().decode()
                except FileNotFoundError:
                    self.log_message(f"Файл ncfg_PRP.xml не найден на устройстве {device['name']}", error=True)
                    sftp.close()
                    ssh.close()
                    continue
                except Exception as e:
                    self.log_message(f"Ошибка чтения файла PRP: {str(e)}", error=True)
                    sftp.close()
                    ssh.close()
                    continue

                # Создаем резервную копию текущего конфига, если он существует и резервной копии нет
                try:
                    sftp.stat(orig_path)
                    self.log_message(f"Резервная копия ncfg_ORIG.xml уже существует на устройстве {device['name']}")
                except FileNotFoundError:
                    try:
                        # Читаем текущий конфиг
                        with sftp.file(cfg_path, 'r') as cfg_file:
                            current_content = cfg_file.read().decode()
                        # Сохраняем резервную копию
                        with sftp.file(orig_path, 'w') as orig_file:
                            orig_file.write(current_content)
                        self.log_message(
                            f"Создана резервная копия ncfg.xml -> ncfg_ORIG.xml на устройстве {device['name']}")
                    except FileNotFoundError:
                        self.log_message(f"Файл ncfg.xml не найден, резервная копия не создана", warning=True)
                    except Exception as e:
                        self.log_message(f"Ошибка при создании резервной копии: {str(e)}", error=True)

                # Записываем новую конфигурацию
                try:
                    with sftp.file(cfg_path, 'w') as cfg_file:
                        cfg_file.write(prp_content)
                    self.log_message(f"Конфигурация PRP успешно активирована на устройстве {device['name']}",
                                     success=True)
                    self.success_count += 1
                except Exception as e:
                    self.log_message(f"Ошибка при активации PRP: {str(e)}", error=True)

                sftp.close()
                ssh.close()

            except Exception as e:
                self.log_message(f"Ошибка при обработке устройства {device['name']}: {str(e)}", error=True)
                continue

        # Добавляем отчет о выполнении операции
        self.log_message(
            f"Операция завершена: успешно обработано {self.success_count} из {len(self.selected_devices)} устройств",
            summary=True)

    def activate_bond(self):
        """Функция 4: Активация BOND"""
        if not self.selected_devices:
            messagebox.showwarning("Предупреждение", "Не выбраны устройства для обработки")
            return

        self.success_count = 0  # Сброс счетчика успешных операций

        for device in self.selected_devices:
            try:
                # Подключаемся к устройству по SSH
                ssh = self.create_ssh_connection(device)
                if not ssh:
                    continue

                self.log_message(f"Активация BOND на устройстве {device['name']} ({device['ip']})")

                sftp = ssh.open_sftp()
                bond_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg_BOND.xml"
                orig_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg_ORIG.xml"
                cfg_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg.xml"

                # Проверяем наличие файла BOND
                try:
                    with sftp.file(bond_path, 'r') as bond_file:
                        bond_content = bond_file.read().decode()
                except FileNotFoundError:
                    self.log_message(f"Файл ncfg_BOND.xml не найден на устройстве {device['name']}", error=True)
                    sftp.close()
                    ssh.close()
                    continue
                except Exception as e:
                    self.log_message(f"Ошибка чтения файла BOND: {str(e)}", error=True)
                    sftp.close()
                    ssh.close()
                    continue

                # Создаем резервную копию текущего конфига, если он существует и резервной копии нет
                try:
                    sftp.stat(orig_path)
                    self.log_message(f"Резервная копия ncfg_ORIG.xml уже существует на устройстве {device['name']}")
                except FileNotFoundError:
                    try:
                        # Читаем текущий конфиг
                        with sftp.file(cfg_path, 'r') as cfg_file:
                            current_content = cfg_file.read().decode()
                        # Сохраняем резервную копию
                        with sftp.file(orig_path, 'w') as orig_file:
                            orig_file.write(current_content)
                        self.log_message(
                            f"Создана резервная копия ncfg.xml -> ncfg_ORIG.xml на устройстве {device['name']}")
                    except FileNotFoundError:
                        self.log_message(f"Файл ncfg.xml не найден, резервная копия не создана", warning=True)
                    except Exception as e:
                        self.log_message(f"Ошибка при создании резервной копии: {str(e)}", error=True)

                # Записываем новую конфигурацию
                try:
                    with sftp.file(cfg_path, 'w') as cfg_file:
                        cfg_file.write(bond_content)
                    self.log_message(f"Конфигурация BOND успешно активирована на устройстве {device['name']}",
                                     success=True)
                    self.success_count += 1
                except Exception as e:
                    self.log_message(f"Ошибка при активации BOND: {str(e)}", error=True)

                sftp.close()
                ssh.close()

            except Exception as e:
                self.log_message(f"Ошибка при обработке устройства {device['name']}: {str(e)}", error=True)
                continue

        # Добавляем отчет о выполнении операции
        self.log_message(
            f"Операция завершена: успешно обработано {self.success_count} из {len(self.selected_devices)} устройств",
            summary=True)

    def check_settings(self):
        """Функция 5: Проверка активных настроек"""
        if not self.selected_devices:
            messagebox.showwarning("Предупреждение", "Не выбраны устройства для обработки")
            return

        self.success_count = 0  # Сброс счетчика успешных операций

        for device in self.selected_devices:
            try:
                # Подключаемся к устройству по SSH
                ssh = self.create_ssh_connection(device)
                if not ssh:
                    continue

                self.log_message(f"Проверка активных настроек на устройстве {device['name']} ({device['ip']})")

                sftp = ssh.open_sftp()
                cfg_path = "/opt/rtsoft/enviroment/setting/NCfg/ncfg.xml"

                # Читаем содержимое файла
                try:
                    with sftp.file(cfg_path, 'r') as remote_file:
                        content = remote_file.read().decode()

                    if '<prp>' in content:
                        self.log_message(f"На устройстве {device['name']} активны настройки PRP", settings=True)
                    elif '<bonding>' in content:
                        self.log_message(f"На устройстве {device['name']} активны настройки BONDING", settings=True)
                    else:
                        self.log_message(f"На устройстве {device['name']} активны стандартные настройки", settings=True)

                    self.success_count += 1

                except FileNotFoundError:
                    self.log_message(f"Файл ncfg.xml не найден на устройстве {device['name']}", error=True)
                except Exception as e:
                    self.log_message(f"Ошибка при проверке настроек: {str(e)}", error=True)

                sftp.close()
                ssh.close()

            except Exception as e:
                self.log_message(f"Ошибка при обработке устройства {device['name']}: {str(e)}", error=True)
                continue

        # Добавляем отчет о выполнении операции
        self.log_message(
            f"Операция завершена: успешно обработано {self.success_count} из {len(self.selected_devices)} устройств",
            summary=True)

    def reboot_devices(self):
        """Перезагрузка выбранных устройств"""
        if not self.selected_devices:
            messagebox.showwarning("Предупреждение", "Не выбраны устройства для обработки")
            return

        if not messagebox.askyesno("Подтверждение", "Вы действительно хотите перезагрузить выбранные устройства?"):
            return

        self.success_count = 0  # Сброс счетчика успешных операций

        for device in self.selected_devices:
            try:
                # Подключаемся к устройству по SSH
                ssh = self.create_ssh_connection(device)
                if not ssh:
                    continue

                self.log_message(f"Перезагрузка устройства {device['name']} ({device['ip']})")

                # Выполняем команду перезагрузки
                success, output = self.execute_ssh_command(ssh, "reboot")

                if success:
                    self.log_message(f"Устройство {device['name']} отправлено на перезагрузку", success=True)
                    self.success_count += 1
                else:
                    self.log_message(f"Ошибка при перезагрузке устройства {device['name']}: {output}", error=True)

                ssh.close()

            except Exception as e:
                self.log_message(f"Ошибка при обработке устройства {device['name']}: {str(e)}", error=True)
                continue

        # Добавляем отчет о выполнении операции
        self.log_message(f"Операция завершена: успешно обработано {self.success_count} из {len(self.selected_devices)} устройств", summary=True)


if __name__ == "__main__":
    root = tk.Tk()

    # Настройка цветов для лога
    style = ttk.Style()
    style.configure("Error.TLabel", foreground="red")
    style.configure("Warning.TLabel", foreground="yellow")

    app = DeviceManagerApp(root)

    # Настройка тегов для текста лога
    app.log_text.tag_config('error', foreground='red')
    app.log_text.tag_config('warning', foreground='yellow')
    app.log_text.tag_config('info', foreground='white')
    app.log_text.tag_config('success', foreground='green')
    app.log_text.tag_config('summary', foreground='purple')
    app.log_text.tag_config('settings', foreground='orange')

    root.mainloop()