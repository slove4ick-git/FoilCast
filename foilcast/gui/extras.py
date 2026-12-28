"""Допоміжні віджети: кнопка «?», плитки головних цифр, вікно «Налаштування», шлях до іконки."""
import os
import sys

from PySide6.QtCore import QPoint, Qt, QUrl
from PySide6.QtGui import QCursor, QDesktopServices, QIcon
from PySide6.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
    QPushButton, QScrollArea, QSpinBox, QToolButton, QToolTip, QVBoxLayout, QWidget,
)

from foilcast.engine import demand as D
from foilcast.engine import settings as S
from foilcast.engine.settings import app_root
from foilcast import i18n as _i18n
from foilcast.i18n import _U
from foilcast.i18n import lazy


def resource(*parts):
    """Файл ресурсу: у EXE — з _internal (PyInstaller), з джерел — від кореня проєкту."""
    base = getattr(sys, "_MEIPASS", None) or app_root()
    return os.path.join(base, *parts)


def app_icon():
    for name in ("app.ico", "app.png"):
        p = resource("assets", name)
        if os.path.isfile(p):
            return QIcon(p)
    return QIcon()


class HelpButton(QToolButton):
    """Кругла кнопка «?»: наведіть — підказка; натисніть — підказка біля кнопки (зручно на ноутбуці)."""

    def __init__(self, text, parent=None):
        super().__init__(parent)
        self.help_text = text
        self.setObjectName("help")
        self.setText("?")
        self.setToolTip(text)
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.NoFocus)
        self.clicked.connect(self.show_help)

    def show_help(self):
        QToolTip.showText(self.mapToGlobal(QPoint(0, self.height())), self.help_text, self)


def with_help(widget, text):
    """Віджет + «?» в одному рядку."""
    box = QHBoxLayout()
    box.setSpacing(6)
    box.setContentsMargins(0, 0, 0, 0)
    box.addWidget(widget)
    box.addWidget(HelpButton(text))
    box.addStretch(1)
    return box


class BigStat(QFrame):
    """Плитка з великою цифрою (A6)."""

    def __init__(self, title, help_text, parent=None):
        super().__init__(parent)
        self.setObjectName("kpi")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 10, 14, 12)
        lay.setSpacing(2)
        head = QHBoxLayout()
        cap = QLabel(title)
        cap.setObjectName("kpiTitle")
        cap.setWordWrap(True)
        head.addWidget(cap, 1)
        head.addWidget(HelpButton(help_text), 0, Qt.AlignTop)
        lay.addLayout(head)
        self.value = QLabel("—")
        self.value.setObjectName("kpiValue")
        self.sub = QLabel("")
        self.sub.setObjectName("kpiSub")
        self.sub.setWordWrap(True)
        lay.addWidget(self.value)
        lay.addWidget(self.sub)

    def set(self, value, sub="", level=""):
        self.value.setText(value)
        self.sub.setText(sub)
        self.setProperty("level", level)
        for w in (self, self.value):
            w.style().unpolish(w)
            w.style().polish(w)


def money(v):
    return f"{v:,.0f} $".replace(*_i18n.thousands_sep("ui"))


class ChoiceBox(QComboBox):
    """Вибір зі списку з тим самим інтерфейсом, що й QSpinBox: value() / setValue() / valueChanged."""

    def __init__(self, options, parent=None):
        super().__init__(parent)
        for value, text in options:
            self.addItem(text, value)
        self.valueChanged = self.currentIndexChanged

    def value(self):
        return self.currentData()

    def setValue(self, value):
        for i in range(self.count()):
            d = self.itemData(i)
            if d == value and isinstance(d, bool) == isinstance(value, bool):
                self.setCurrentIndex(i)
                return


class LineBox(QLineEdit):
    """0.9.0: текстове поле з інтерфейсом QSpinBox (value / setValue / valueChanged)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.valueChanged = self.textChanged

    def value(self):
        return self.text().strip()

    def setValue(self, value):
        self.setText(str(value or ""))


_EV = lazy({"default": "Як зараз (типове правило)", "order": "Дата заявки", "advance1_paid": "Оплата 1-ї частини",
     "production": "Дата виготовлення", "shipment": "Відправлення з порту", "hub_arrival": "Прибуття в хаб (Польща)",
     "dispatch": "Відправлення з хабу (Європою)", "delivery": "Доставка"}, "ui")._data          # raw тексти; переклад — через CHOICE_TEXT (lazy)
_CHOICE_RAW = {
    ("purchase_forecast", "method"): D.METHOD_LABELS._data,      # вихідні тексти; переклад — мовою ІНТЕРФЕЙСУ
    ("purchase_forecast", "ly_years"): {"auto": "Автоматично (2 роки, якщо є ≥ 26 міс.)", "1": "1 рік", "2": "2 роки"},
    # (друга частина словника; раніше додавалась через update)
    ("purchase_forecast", "stock_days_basis"): {"forecast": "За прогнозом уперед (рекомендовано)",
                                                 "history": "За середнім (як 1.16)"},
    ("purchase_forecast", "safety_basis"): {"avg": "Прогнозу цього місяця (як 1.16)",
                                            "forecast": "Прогнозу наступних місяців"},
    ("purchase_forecast", "show_legacy_stock_days"): {True: "Показувати", False: "Не показувати"},
    ("update", "mode"): {"off": "Вимкнено", "folder": "Папка (локальна або мережева)",
                         "github": "GitHub (останній реліз, потрібен інтернет)"},
    ("update", "auto_check"): {True: "Перевіряти автоматично", False: "Лише кнопкою «Перевірити оновлення»"},
    **{("zayavky", "payment_triggers", _p, "event"): _EV for _p in ("adv1", "adv2", "rest")},
    ("purchase_forecast", "level"): {"code": "Для кожного коду окремо (як 1.16)",
                                     "spec": "За специфікацією (товщина × ширина)"},
}
CHOICE_TEXT = lazy(_CHOICE_RAW, "ui")                    # значення перекладаються при доступі; D.METHOD_LABELS — теж ліниве
BOOL_TEXT = lazy({True: "Так", False: "Ні"}, "ui")
# Поля, що діють лише для методів «минулого року» / лише для «сезону» / лише за увімкненого перемикача
LY_ONLY = {("purchase_forecast", "ly_years"), ("purchase_forecast", "trend", "enabled"),
           ("purchase_forecast", "outlier_cap", "enabled"), ("purchase_forecast", "min_history_months")}
SEASON_ONLY = {("purchase_forecast", "season_window")}
TREND_SUB = {("purchase_forecast", "trend", k) for k in ("months", "min", "max")}
CAP_SUB = {("purchase_forecast", "outlier_cap", "factor")}
BT_SUB = {("purchase_forecast", "backtest", "months")}
SAFETY_SUB = {("purchase_forecast", "safety_basis")}
FORECAST_DAYS_ONLY = {("purchase_forecast", "show_legacy_stock_days")}
DECIMALS = {("purchase_forecast", "trend", "min"): 2, ("purchase_forecast", "trend", "max"): 2,
            ("markup", "default_pct"): 2}


# (шлях у settings.json, підпис, підказка, суфікс)
FIELDS = lazy([
    ("СТРОКИ ПОСТАЧАННЯ", None, None, None),
    (("lead_times", "production_days"), "Виготовлення, днів",
     "Скільки днів постачальник виготовляє партію після оплати 1-ї частини авансу. "
     "Орієнтовна дата виготовлення = дата оплати 1-ї частини + ці дні.", " дн."),
    (("lead_times", "transit_days"), "Доставка, днів",
     "Скільки днів партія їде до нас після оплати 2-ї частини авансу (відвантаження морем).", " дн."),
    (("lead_times", "rest_after_port_days"), "Оплата залишку після відправлення з порту, днів",
     "Типовий строк: планова дата оплати залишку = «Дата відправлення з порту» + ці дні. Строк постачальника "
     "(лист «Постачальники») і ручне значення в рядку заявки — у пріоритеті.", " дн."),
    (("lead_times", "rest_days"), "Прогноз оплати залишку після оплати 2-ї частини, днів",
     "Лише для прогнозу: поки в заявці немає дати відправлення з порту, дата оплати залишку = дата оплати "
     "2-ї частини авансу + ці дні. Так само — для рекомендованих закупівель.", " дн."),
    ("НАЦІНКА ПОСЕРЕДНИКА (@@INT@@)", None, None, None),
    (("markup", "default_pct"), "Націнка @@INT@@, %",
     "Скільки відсотків додає посередник @@INT@@ до суми, яку він платить виробнику нашими грошима. Діє для "
     "фольги й лаків. Окремі папки / коди — шаблон виключень, лист «Націнка посередника» (у пріоритеті).", " %"),
    ("ТИПОВІ ЧАСТКИ АВАНСУ (якщо в заявці немає ні ручних часток, ні постачальника)", None, None, None),
    (("purchase_forecast", "shares", 0), "1-ша частина, %", "Скільки відсотків вартості платимо першою частиною "
     "(постачальник бере заявку в роботу). Сума трьох часток = 100.", " %"),
    (("purchase_forecast", "shares", 1), "2-га частина, %", "Скільки відсотків платимо перед відвантаженням.", " %"),
    (("purchase_forecast", "shares", 2), "3-тя частина (залишок), %", "Скільки відсотків платимо після приходу. "
     "0 — якщо умови 40/60/0 (тоді 2-га частина — уся решта вартості).", " %"),
    ("ВІД ЯКОЇ ПОДІЇ РАХУВАТИ ОПЛАТУ ЧАСТИН (необов'язково; «Як зараз» — без змін)", None, None, None),
    (("zayavky", "payment_triggers", "adv1", "event"), "1-ша частина: від події",
     "Планова дата цієї частини = дата обраної події + дні нижче. «Як зараз» — правило профілю / стандартне. Поки події "
     "немає (дата не внесена), береться стандартна планова дата як прогноз. Діє на «План оплат», «Оплати_список» і "
     "«Зведення»; формули файла заявок Excel не змінюються.", ""),
    (("zayavky", "payment_triggers", "adv1", "days"), "1-ша частина: днів після події",
     "Зсув від дати події; від'ємне число — раніше за подію. Діє, лише якщо подію обрано.", " дн."),
    (("zayavky", "payment_triggers", "adv2", "event"), "2-га частина: від події",
     "Планова дата цієї частини = дата обраної події + дні нижче. «Як зараз» — правило профілю / стандартне. Поки події "
     "немає (дата не внесена), береться стандартна планова дата як прогноз. Діє на «План оплат», «Оплати_список» і "
     "«Зведення»; формули файла заявок Excel не змінюються.", ""),
    (("zayavky", "payment_triggers", "adv2", "days"), "2-га частина: днів після події",
     "Зсув від дати події; від'ємне число — раніше за подію. Діє, лише якщо подію обрано.", " дн."),
    (("zayavky", "payment_triggers", "rest", "event"), "Завершальна оплата: від події",
     "Планова дата цієї частини = дата обраної події + дні нижче. «Як зараз» — правило профілю / стандартне. Поки події "
     "немає (дата не внесена), береться стандартна планова дата як прогноз. Діє на «План оплат», «Оплати_список» і "
     "«Зведення»; формули файла заявок Excel не змінюються.", ""),
    (("zayavky", "payment_triggers", "rest", "days"), "Завершальна оплата: днів після події",
     "Зсув від дати події; від'ємне число — раніше за подію. Діє, лише якщо подію обрано.", " дн."),
    ("ПРОГНОЗ ЗАКУПІВЕЛЬ", None, None, None),
    ("МЕТОД ПРОГНОЗУ СПИСАННЯ (як рахувати, скільки фольги піде у виробництво щомісяця)", None, None, None),
    (("purchase_forecast", "method"), "Метод прогнозу",
     "Як програма передбачає списання на наступні місяці:\n\n"
     + "\n\n".join(f"• {D.METHOD_LABELS[m]} — {D.METHOD_HELP[m]}" for m in D.METHODS), ""),
    (("purchase_forecast", "avg_months"), "Середнє списання за, міс.",
     "За скільки останніх повних місяців рахувати середнє списання у виробництво.", " міс."),
    (("purchase_forecast", "season_window"), "Сезон: сусідніх місяців з кожного боку",
     "Лише для «Як сезон минулого року». 1 — беремо місяць минулого року й по одному сусідньому (3 місяці, "
     "сам місяць важить удвічі більше). Більше число — сильніше згладжування, але сезонний пік «розмивається».",
     " міс."),
    (("purchase_forecast", "ly_years"), "Скільки минулих років брати",
     "Лише для методів «минулого року». «Автоматично» — два роки, якщо файл «Списано» охоплює щонайменше 26 "
     "місяців, інакше один. Два роки надійніші: один невдалий рік менше спотворює прогноз.", ""),
    (("purchase_forecast", "trend", "enabled"), "Враховувати тренд",
     "Лише для методів «минулого року». «Так» — програма порівнює останні місяці з тими самими місяцями "
     "минулого року і множить прогноз на це відношення (споживання зросло на 20 % — прогноз теж +20 %). "
     "Потрібно ≥ 15 місяців історії, інакше тренд не застосовується.", ""),
    (("purchase_forecast", "trend", "months"), "Тренд: порівнювати останні, міс.",
     "Скільки останніх повних місяців порівнювати з тими самими місяцями минулого року.", " міс."),
    (("purchase_forecast", "trend", "min"), "Тренд: не менше ніж ×",
     "Нижня межа коефіцієнта тренду. 0,5 — прогноз не впаде більше ніж удвічі від минулого року, навіть якщо "
     "останні місяці були дуже слабкими.", ""),
    (("purchase_forecast", "trend", "max"), "Тренд: не більше ніж ×",
     "Верхня межа коефіцієнта тренду. 2 — прогноз не виросте більше ніж удвічі від минулого року через один "
     "великий тираж в останні місяці.", ""),
    (("purchase_forecast", "outlier_cap", "enabled"), "Обрізати разові тиражі минулого року",
     "Лише для методів «минулого року». «Так» — якщо в якомусь місяці минулого року списали аномально багато "
     "(більше ніж «у скільки разів» × звичайний місяць коду), у прогноз іде не все, а лише ця межа. "
     "Кожен такий випадок буде видно у звіті. Типово вимкнено.", ""),
    (("purchase_forecast", "outlier_cap", "factor"), "Разовий тираж: у скільки разів більше звичайного",
     "Межа для обрізання: «звичайний місяць» — медіана ненульових місяців коду за рік. 3 — усе, що більше за "
     "потрійний звичайний місяць, вважається разовим тиражем.", ""),
    (("purchase_forecast", "min_history_months"), "Мінімум історії для методів минулого року, міс.",
     "Якщо файл «Списано» коротший — для всіх кодів використовується «Середнє за останні місяці», а у звіті "
     "написано чому. 13 — мінімум (місяць минулого року + поточний).", " міс."),
    (("purchase_forecast", "backtest", "enabled"), "Перевіряти точність методів",
     "«Так» — на листі «Прогноз закупівель» з'явиться блок «Точність методів»: програма перевіряє всі методи на "
     "ваших останніх місяцях (прогнозує кожен місяць так, ніби це робили напередодні) і показує помилку WAPE. "
     "Найточніший метод — рекомендація; сам метод не змінюється.", ""),
    (("purchase_forecast", "backtest", "months"), "Перевірка точності: місяців",
     "Скільки останніх повних місяців перевіряти. Більше — надійніша оцінка, але потрібно більше історії: "
     "мінімум історії для методів минулого року (13) + ці місяці. Типово 3 (потрібно ≥ 16 міс.).", " міс."),
    (("purchase_forecast", "horizon_months"), "Горизонт прогнозу, міс.",
     "На скільки місяців уперед будувати прогноз закупівель.", " міс."),
    (("purchase_forecast", "min_batch_kg"), "Мінімальна партія, @@UNIT@@",
     "Замовлення округлюється вгору до кратного цьому числу. 0 — без округлення.", " @@UNIT@@"),
    (("purchase_forecast", "review_months"), "Одна заявка — на скільки місяців наперед",
     "Скільки місяців споживання закриває одна рекомендована заявка (від приходу партії).\n\n"
     "Приклад: 2 — якщо в березні запасу забракне, програма порадить одну заявку на березень і квітень, а не дві "
     "окремі. Наступна заявка — з травня.\n\n"
     "Якщо заявка вже запізнюється (не встигає до дефіциту), вона одразу покриває всі місяці до свого приходу плюс "
     "ці місяці після приходу — замість кількох дрібних заявок з однаковою датою.\n\n"
     "Більше число — рідші, але більші заявки (більше грошей заморожено в запасі). 1 — окрема заявка на кожен "
     "місяць (як у версії 1.17). Типово 2.", " міс."),
    (("purchase_forecast", "level"), "Прогноз закупівель рахувати",
     "«Для кожного коду окремо» (як 1.16) — кожен код має свій запас і свої заявки.\n«За специфікацією "
     "(товщина × ширина)» — коди однакової фольги (з назви, напр. «20 AL … 650 мм») рахуються разом: їхні залишки й "
     "списання сумуються, а рекомендована кількість ділиться між кодами пропорційно списанню за 12 місяців (без "
     "списань — порівну). Залишок одного коду покриває нестачу іншого. Коди, у назві яких специфікацію не "
     "розпізнано, рахуються окремо.", ""),
    ("ЗАПАС І СТРАХОВИЙ ЗАПАС", None, None, None),
    (("purchase_forecast", "safety_months"), "Страховий запас, міс.",
     "Скільки місяців споживання тримати «про запас». Прогноз радить замовити, коли запас опускається нижче.",
     " міс."),
    (("purchase_forecast", "safety_basis"), "Страховий запас від",
     "Скільки тримати «про запас» на кінець місяця.\n«Прогнозу цього місяця (як 1.16)» — страхові місяці × "
     "прогноз того самого місяця.\n«Прогнозу наступних місяців» — запас покриває прогноз місяців, що йдуть далі: "
     "перед сезонним піком програма порадить замовити раніше й більше.", ""),
    (("purchase_forecast", "stock_days_basis"), "«Запасу вистачить, днів» рахувати",
     "«За прогнозом уперед» (рекомендовано) — програма «витрачає» «Всього» (склад + замовлене) місяць за місяцем "
     "за прогнозом списання: якщо попереду сезонний пік, днів буде менше. «> N» — запасу вистачає довше за "
     "горизонт прогнозу.\n«За середнім (як 1.16)» — «Всього» / середнє списання за останні місяці. Від цієї "
     "цифри залежать кольори й «Статус» у «Зведенні».", ""),
    (("purchase_forecast", "show_legacy_stock_days"), "Колонка днів за середнім (1.16)",
     "Тимчасова колонка «Днів (за середнім, 1.16)» на листі «Прогноз закупівель» — щоб порівняти нові дні зі "
     "старими. Коли перевірите — вимкніть.", ""),
    ("ПЛАН ОПЛАТ", None, None, None),
    (("zayavky", "payment_plan", "plan_days"), "План оплат: днів наперед",
     "Скільки днів після сьогодні показувати в «Плані оплат» і на листі «Для бухгалтерії» разом із простроченими.",
     " дн."),
    (("zayavky", "payment_plan", "default_days"), "Днів наперед (типово)",
     "Скільки днів уперед показувати оплати у файлі результату і в плитці «Оплатити за … днів».", " дн."),
    ("ОНОВЛЕННЯ ПРОГРАМИ", None, None, None),
    (("update", "mode"), "Джерело оновлень",
     "Звідки програма бере нові версії. «Папка» — спільна мережева папка, куди адміністратор кладе файли релізу "
     "(latest.json, latest.json.sig і ZIP-пакет, можна скопіювати з GitHub Release) — працівникам інтернет не потрібен. "
     "Будь-яке оновлення перевіряється цифровим підписом і встановлюється лише після вашої згоди.", ""),
    (("update", "folder_path"), "Папка оновлень",
     "Шлях до папки з файлами релізу, наприклад \\\\<server>\\<share>\\FoilCast. Використовується лише для джерела «Папка».", ""),
    (("update", "github_repo"), "Репозиторій GitHub",
     "Публічний репозиторій у вигляді «власник/назва». Використовується лише для джерела «GitHub».", ""),
    (("update", "auto_check"), "Перевірка оновлень",
     "Автоматично — під час запуску та кожні 4 години. Інакше — лише кнопкою «Перевірити оновлення».", ""),
], "ui")


ADVANCED_SECTIONS = lazy(("ВІД ЯКОЇ ПОДІЇ РАХУВАТИ ОПЛАТУ ЧАСТИН (необов'язково; «Як зараз» — без змін)", "ПРОГНОЗ ЗАКУПІВЕЛЬ", "ЗАПАС І СТРАХОВИЙ ЗАПАС",
                     "МЕТОД ПРОГНОЗУ СПИСАННЯ (як рахувати, скільки фольги піде у виробництво щомісяця)",), "ui")


def first_sentence(text):
    """Перше речення підказки — коротке пояснення під полем (повне — під «?»)."""
    t = str(text or "").strip().split("\n")[0]
    for sep in (". ", "! ", "? "):
        if sep in t:
            t = t.split(sep)[0] + sep.strip()
            break
    return t


class SettingsDialog(QDialog):
    """A3: прості поля замість settings.json. Пише лише змінені параметри, решту файла не чіпає."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(_U("Налаштування"))
        self.setWindowIcon(app_icon())
        lay = QVBoxLayout(self)
        intro = QLabel(_U("Змінюйте значення й натисніть «Зберегти». Нові значення діють з наступного "
            "формування звіту. Наведіть мишу на «?» — там пояснення."))
        intro.setWordWrap(True)
        intro.setObjectName("muted")
        lay.addWidget(intro)
        # 1.31.0: вкладки «Основне» (строки, націнка, частки, план оплат) і «Розширене» (прогноз закупівель)
        from PySide6.QtWidgets import QTabWidget
        tabs = QTabWidget()
        grids, rows = {}, {}
        for key, title in (("main", _U("Основне")), ("adv", _U("Розширене"))):
            body = QWidget()
            body.setObjectName("page")
            g = QGridLayout(body)
            g.setVerticalSpacing(4)
            g.setColumnStretch(0, 1)
            sc = QScrollArea()
            sc.setWidgetResizable(True)
            sc.setFrameShape(QFrame.NoFrame)
            sc.setWidget(body)
            tabs.addTab(sc, title)
            grids[key], rows[key] = g, 0
        eff = S.load_effective()[0]
        self.profile_id = eff.get("input_profile")                # 6.0: «Повернути типові» — типові значення ПРОФІЛЮ
        self.editors = {}
        self.labels = {}
        tab = "main"
        skipping = False
        mk_head = _U("НАЦІНКА ПОСЕРЕДНИКА (@@INT@@)")
        mk_on = bool((eff.get("markup") or {}).get("enabled"))
        for path, label, help_text, suffix in FIELDS:
            if label is None:
                skipping = (path == mk_head and not mk_on)       # 6.0: без посередника розділ «Націнка» не показується
                if skipping:
                    continue
                tab = "adv" if path in ADVANCED_SECTIONS else "main"
                grid, r = grids[tab], rows[tab]
                h = QLabel(path)
                h.setObjectName("section")
                grid.addWidget(h, r, 0, 1, 3)
                rows[tab] = r + 1
                continue
            if skipping:
                continue
            grid, r = grids[tab], rows[tab]
            typ, lo, hi = S.EDITABLE[path]
            if typ == S.TEXT:
                ed = LineBox()
                ed.setMaxLength(hi)
                ed.setMinimumWidth(260)
            elif typ == S.CHOICE:
                names = CHOICE_TEXT.get(path, BOOL_TEXT if isinstance(lo[0], bool) else {})
                ed = ChoiceBox([(v, names.get(v, str(v))) for v in lo])
                ed.setMinimumWidth(260)
            else:
                ed = QSpinBox() if typ is int else QDoubleSpinBox()
                if typ is not int:
                    ed.setDecimals(DECIMALS.get(path, 0 if path[1] in ("min_batch_kg", "shares") else 1))
                ed.setRange(lo, hi)
                ed.setSuffix(suffix)
                ed.setMinimumWidth(120)
            ed.setValue(S.get_path(eff, path))
            lbl = QLabel(label)
            lbl.setWordWrap(True)
            grid.addWidget(lbl, r, 0)
            grid.addWidget(ed, r, 1)
            grid.addWidget(HelpButton(help_text), r, 2)
            note = QLabel(first_sentence(help_text))
            note.setObjectName("muted")
            note.setWordWrap(True)
            grid.addWidget(note, r + 1, 0, 1, 3)
            self.editors[path] = ed
            self.labels[path] = lbl
            rows[tab] = r + 2
        grid = grids["adv"]
        r = rows["adv"]
        tabs.setMinimumHeight(440)
        lay.addWidget(tabs, 1)
        self.method_lbl = QLabel()
        self.method_lbl.setWordWrap(True)
        self.method_lbl.setObjectName("muted")
        grid.addWidget(self.method_lbl, r, 0, 1, 3)
        for p in (("purchase_forecast", "method"), ("purchase_forecast", "trend", "enabled"),
                  ("purchase_forecast", "outlier_cap", "enabled"), ("purchase_forecast", "backtest", "enabled"),
                  ("purchase_forecast", "stock_days_basis"), ("purchase_forecast", "safety_months")):
            self.editors[p].valueChanged.connect(self._sync_forecast)
        self._sync_forecast()
        self.sum_lbl = QLabel()
        lay.addWidget(self.sum_lbl)
        for i in range(3):
            self.editors[("purchase_forecast", "shares", i)].valueChanged.connect(self._check_sum)
        self._check_sum()
        ref = QLabel(_U("ЕТАЛОН (перевірка після оновлення програми)"))
        ref.setObjectName("section")
        lay.addWidget(ref)
        rrow = QHBoxLayout()
        self.ref_make = QPushButton(_U("Створити еталон з поточних файлів"))
        self.ref_check = QPushButton(_U("Перевірити на еталоні"))
        self.ref_make.clicked.connect(lambda: self._ref("make"))
        self.ref_check.clicked.connect(lambda: self._ref("check"))
        rrow.addWidget(self.ref_make)
        rrow.addWidget(self.ref_check)
        rrow.addWidget(HelpButton(_U("Еталон — знеособлена копія ваших файлів (коди, назви, постачальники замінено, суми "
            "помножено) і результати звіту по ній. Після встановлення нової версії програма "
            "порівнює результат з еталоном: якщо щось змінилося — ви одразу бачите що. Створюйте "
            "еталон, коли звіт перевірено й він правильний.")))
        rrow.addStretch(1)
        lay.addLayout(rrow)
        self.ref_lbl = QLabel()
        self.ref_lbl.setWordWrap(True)
        self.ref_lbl.setObjectName("muted")
        lay.addWidget(self.ref_lbl)
        self._ref_status()
        row = QHBoxLayout()
        ex = QPushButton(_U("Відкрити шаблон виключень"))
        ex.setToolTip(_U("Excel-файл зі списком папок, які не потрапляють у звіт (напівфабрикати тощо)"))
        ex.clicked.connect(self.open_exceptions)
        pv = QPushButton(_U("Попередження…"))
        pv.setToolTip(_U("Перелік попереджень (лист «Проблеми»): які показувати у програмі та у файлі результату"))
        pv.clicked.connect(lambda: ProblemsDialog(self).exec())
        row.addWidget(pv)
        rs = QPushButton(_U("Повернути типові"))
        rs.setToolTip(_U("Підставити заводські значення (зберегти — кнопкою «Зберегти»)"))
        rs.clicked.connect(self.reset)
        row.addWidget(ex)
        row.addWidget(rs)
        row.addStretch(1)
        lay.addLayout(row)
        bb = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Save).setText(_U("Зберегти"))
        bb.button(QDialogButtonBox.Cancel).setText(_U("Скасувати"))
        bb.accepted.connect(self.save)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.saved_path = None

    def _ref_status(self):
        import json
        from foilcast.engine import reference
        p = os.path.join(app_root(), reference.REF_DIR, "digest.json")
        if not os.path.isfile(p):
            self.ref_lbl.setText(_U("Еталон ще не створено."))
            self.ref_check.setEnabled(False)
            return
        try:
            with open(p, encoding="utf-8") as fh:
                m = json.load(fh)["meta"]
            self.ref_lbl.setText(_U("Еталон: створено {p1} версією {p2}, дата звіту {p3}, кодів {p4}.", p1=m['created'][:16].replace('T', ' '), p2=m['version'], p3=m['today'], p4=m['codes']))
        except Exception:
            self.ref_lbl.setText(_U("Еталон пошкоджено — створіть заново."))
        self.ref_check.setEnabled(True)

    def _ref(self, mode):
        from PySide6.QtWidgets import QApplication
        par = self.parent()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            if mode == "make":
                res = par.create_reference() if par is not None and hasattr(par, "create_reference") else None
                if res:
                    self.ref_lbl.setText(res)
            else:
                from foilcast.engine import reference
                r = reference.compare()
                self.ref_lbl.setText((_U("✔ Результат збігається з еталоном.") if r["status"] == "PASS" else
                                      _U("✖ Є відмінності від еталона:\n") + "\n".join(r["diffs"][:12])))
        except Exception as exc:  # noqa: BLE001
            self.ref_lbl.setText(_U("Не виконано: {exc}", exc=exc))
        finally:
            QApplication.restoreOverrideCursor()
        if mode == "make":
            self._ref_status()

    def _check_sum(self):
        tot = sum(self.editors[("purchase_forecast", "shares", i)].value() for i in range(3))
        ok = abs(tot - 100) < 0.01
        self.sum_lbl.setText(_U("Сума часток: {tot:g} %", tot=tot) + ("" if ok else _U(" — має бути 100 %")))
        self.sum_lbl.setStyleSheet("" if ok else "color: #C2271D; font-weight: 600;")
        return ok

    def _sync_forecast(self, *_):
        """Недоречні для обраного методу поля — неактивні; під списком — що означає обраний метод."""
        method = self.editors[("purchase_forecast", "method")].value()
        ly = method in D.LY_METHODS
        trend = self.editors[("purchase_forecast", "trend", "enabled")].value()
        cap = self.editors[("purchase_forecast", "outlier_cap", "enabled")].value()
        stock_days_basis = self.editors[("purchase_forecast", "stock_days_basis")].value()
        safety_months = self.editors[("purchase_forecast", "safety_months")].value()
        for p in self.editors:
            on = True
            if p in LY_ONLY:
                on = ly
            elif p in SEASON_ONLY:
                on = method == "ly_season"
            elif p in TREND_SUB:
                on = ly and trend
            elif p in CAP_SUB:
                on = ly and cap
            elif p in BT_SUB:
                on = bool(self.editors[("purchase_forecast", "backtest", "enabled")].value())
            elif p in SAFETY_SUB:
                on = safety_months > 0
            elif p in FORECAST_DAYS_ONLY:
                on = stock_days_basis == "forecast"
            self.editors[p].setEnabled(on)
            self.labels[p].setEnabled(on)
        self.method_lbl.setText(f"«{D.METHOD_LABELS[method]}»: {D.METHOD_HELP[method]}")

    def values(self):
        return {p: ed.value() for p, ed in self.editors.items()}

    def reset(self):
        for p, v in S.defaults_for_editable(getattr(self, "profile_id", None)).items():
            if p in self.editors:
                self.editors[p].setValue(v)

    def save(self):
        if not self._check_sum():
            QMessageBox.warning(self, _U("Налаштування"), _U("Сума трьох часток авансу має дорівнювати 100 %."))
            return
        try:
            # 1.23.0: застарілі правила заявок у settings.json — спершу міграція (копія settings.json.bak_…)
            bak, _kept, _reset = S.migrate_settings_file()
            if bak:
                self.migrated_backup = bak
            self.saved_path = S.save_user(self.values())
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, _U("Налаштування"), _U("Не збережено: {exc}", exc=exc))
            return
        self.accept()

    def open_exceptions(self):
        eff = S.load_effective()[0]
        p = eff.get("exceptions_file") or "templates/exceptions.xlsx"
        if not os.path.isabs(p):
            p = os.path.join(app_root(), p)
        from foilcast.engine import exceptions
        if not os.path.isfile(p):
            exceptions.write_template(p)
        else:
            try:   # 1.22.0: до наявного шаблону додається лист «Націнка посередника» (інші листи не змінюються)
                exceptions.ensure_markup_sheet(p)
            except OSError as exc:
                QMessageBox.warning(self, _U("Шаблон виключень"), _U("Лист «Націнка посередника» не додано: {exc}\nЗакрийте файл у Excel і спробуйте ще раз.", exc=exc))
        QDesktopServices.openUrl(QUrl.fromLocalFile(p))


class ProblemsDialog(QDialog):
    """1.20.0: перелік правил-попереджень з галочками «У програмі» / «У файлі» (settings.json → problems_visibility).
    Вимкнене попередження лише не показується — обробка й розрахунки від цього не змінюються."""

    def __init__(self, parent=None):
        from PySide6.QtWidgets import QTableWidget, QTableWidgetItem, QHeaderView, QAbstractItemView
        from foilcast.engine import problem_info as PI
        super().__init__(parent)
        self.setWindowTitle(_U("Попередження"))
        self.setWindowIcon(app_icon())
        self.resize(980, 620)
        lay = QVBoxLayout(self)
        intro = QLabel(_U("Зніміть галочку «У програмі», щоб попередження не показувалось у вікні програми "
            "(перевірка перед запуском, підсумок, журнал). Зніміть «У файлі» — його не буде на "
            "листах «Проблеми» і «Огляд» результату. Розрахунки від цього не змінюються. "
            "Критичні (🔴) вимикайте обережно."))
        intro.setWordWrap(True)
        intro.setObjectName("muted")
        lay.addWidget(intro)
        eff = S.load_effective()[0]
        vis = eff.get("problems_visibility") or {}
        rows = PI.catalog()
        t = QTableWidget(len(rows), 5)
        t.setHorizontalHeaderLabels([_U("Важливість"), _U("Попередження"), _U("Код"), _U("У програмі"), _U("У файлі")])
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setSelectionMode(QAbstractItemView.NoSelection)
        t.verticalHeader().setVisible(False)
        self.table, self.kinds = t, []
        for i, (kind, title, lvl, act) in enumerate(rows):
            self.kinds.append(kind)
            for j, txt in enumerate((PI.LEVELS.get(lvl, ""), title, kind)):
                it = QTableWidgetItem(txt)
                it.setToolTip(act)
                t.setItem(i, j, it)
            for j, where in ((3, "app"), (4, "file")):
                it = QTableWidgetItem()
                it.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
                it.setCheckState(Qt.Checked if (vis.get(kind) or {}).get(where, True) else Qt.Unchecked)
                t.setItem(i, j, it)
        h = t.horizontalHeader()
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        for j in (0, 2, 3, 4):
            h.setSectionResizeMode(j, QHeaderView.ResizeToContents)
        lay.addWidget(t, 1)
        row = QHBoxLayout()
        for txt, fn in ((_U("Показувати всі"), lambda: self._set_all(True)),
                        (_U("Інфо (⚪) — лише у файлі"), self._info_file_only)):
            b = QPushButton(txt)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch(1)
        lay.addLayout(row)
        bb = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Save).setText(_U("Зберегти"))
        bb.button(QDialogButtonBox.Cancel).setText(_U("Скасувати"))
        bb.accepted.connect(self.save)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _set_all(self, on):
        for i in range(self.table.rowCount()):
            for j in (3, 4):
                self.table.item(i, j).setCheckState(Qt.Checked if on else Qt.Unchecked)

    def _info_file_only(self):
        from foilcast.engine import problem_info as PI
        for i, kind in enumerate(self.kinds):
            if PI.level(kind) == 3:
                self.table.item(i, 3).setCheckState(Qt.Unchecked)
                self.table.item(i, 4).setCheckState(Qt.Checked)

    def values(self):
        return {kind: {"app": self.table.item(i, 3).checkState() == Qt.Checked,
                       "file": self.table.item(i, 4).checkState() == Qt.Checked}
                for i, kind in enumerate(self.kinds)}

    def save(self):
        try:
            S.save_problems_visibility(self.values())
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, _U("Попередження"), _U("Не збережено: {exc}", exc=exc))
            return
        self.accept()
