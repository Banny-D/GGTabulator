from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, DecimalException, InvalidOperation, ROUND_CEILING
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl.utils import get_column_letter


@dataclass
class Order:
    items: Counter = field(default_factory=Counter)
    amount: Decimal = Decimal(0)


@dataclass
class Group:
    row: int
    price: Decimal
    count: int = 0
    adjustment: Decimal = Decimal(0)
    total: Decimal = Decimal(0)


def text(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return '' if value is None else str(value).strip()


def number(value, location):
    try:
        result = Decimal(text(value))
        if result.is_finite():
            return result
    except InvalidOperation:
        pass
    raise ValueError(f'{location} 必须填写数字，当前值为“{text(value)}”')


def cents(amount):
    return amount.quantize(Decimal('0.01'), rounding=ROUND_CEILING)


def read_paid(book):
    paid = {}
    if 'paid' not in book.sheetnames:
        return paid
    try:
        for row, (name, value) in enumerate(book['paid'].iter_rows(max_col=2, values_only=True), 1):
            cn = text(name)
            if row == 1 and cn.lower() == 'cn':
                continue
            if not cn and not text(value):
                continue
            # 旧版模板把两条说明写在付款数据中。
            if cn in ('注：cn可重复', '注：paid表可以清空或删除，不影响程序运行'):
                continue
            if not cn:
                raise ValueError(f'paid!A{row} 缺少 CN')
            amount = number(value, f'paid!B{row} 已交金额')
            try:
                total = paid.get(cn, 0) + amount
                cents(total)
            except DecimalException as error:
                raise ValueError(f'paid!B{row} 金额超出可计算范围') from error
            paid[cn] = total
    except (ValueError, OSError, BadZipFile, ParseError, KeyError) as error:
        print(f'警告：退补表读取中断（{error}），仅使用此前已读取的付款记录继续计算。')
    return {cn: cents(amount) for cn, amount in paid.items()}


def read_symbols(book):
    symbols = {}
    if 'symbol' in book.sheetnames:
        rows = book['symbol'].iter_rows(max_col=2, values_only=True)
        for row, (name, alias) in enumerate(rows, 1):
            name, alias = text(name), text(alias)
            if not name or not alias:
                continue
            if name in symbols and symbols[name] != alias:
                raise ValueError(f'symbol!A{row} 商品“{name}”有多个简称')
            symbols[name] = alias
    return symbols


def unique_group_name(name, used):
    candidate = name
    suffix = 1
    while any(candidate + label in used for label in ('', '总数', '总价')):
        suffix += 1
        candidate = f'{name}_{suffix}'
    if candidate != name:
        print(f'警告：分盒名“{name}”与已有列名冲突，已改为“{candidate}”。')
    used.update((candidate, candidate + '总数', candidate + '总价'))
    return candidate


def buyers(values, quantity, row):
    if type(quantity) not in (int, float) or quantity < 0 or quantity % 1:
        raise ValueError(f'C{row} 数量必须是非负整数')
    quantity = int(quantity)
    names = [text(value) for value in values]
    for i in range(quantity):
        if i >= len(names) or not names[i]:
            cell = f'{get_column_letter(i + 4)}{row}'
            raise ValueError(f'{cell} 缺少 CN，数量为 {quantity}，请从 D 列连续填写')
    for i in range(quantity, len(names)):
        if names[i]:
            raise ValueError(f'{get_column_letter(i + 4)}{row} 多填了 CN，数量为 {quantity}')
    return names[:quantity]


def calculate(sheet, symbols):
    groups = {}
    orders = defaultdict(dict)
    used = {'cn', '总数', '总价', '已交', '蓝退红补'}
    default_price = Decimal(0)
    for row, values in enumerate(sheet.values, 1):
        if row != 1 and not any(text(v) for v in values):
            continue
        name, adjustment, quantity, *names = values + (None,) * max(0, 4 - len(values))
        name = text(name)
        if not name:
            raise ValueError(f'A{row} 缺少分盒或商品名称')
        if row == 1 or (not text(adjustment) and not text(quantity)):
            group_name = unique_group_name(name, used)
            labels = {}
            if text(names[0]):
                price = number(names[0], f'D{row} 分盒均价')
            else:
                price = default_price
                print(f'提示：D{row} 均价为空，按 {price} 元计算。')
            if row == 1:
                default_price = price
            elif any(text(v) for v in names[1:]):
                raise ValueError(f'第 {row} 行分盒均价后有多余内容，请检查调价、数量和 CN')
            group = Group(row, price)
            groups[group_name] = group
            continue

        adjustment = number(adjustment, f'B{row} 调价')
        people = buyers(names, quantity, row)
        label = symbols.get(name, name)
        if label[0].isdigit() or label[-1].isdigit():
            label = '/' + label + ':'
        if labels.setdefault(label, name) != name:
            raise ValueError(f'A{row} 商品“{name}”与“{labels[label]}”的简称“{label}”重复')

        # 先合并均价与调价，再按每件向上进到分。
        unit = cents(group.price + adjustment)
        group.count += len(people)
        group.adjustment += adjustment * len(people)
        group.total += unit * len(people)
        for cn in people:
            order = orders[cn].setdefault(group_name, Order())
            order.items[label] += 1
            order.amount += unit

    if not groups:
        raise ValueError('排表为空，请检查第一个工作表')
    for name, group in groups.items():
        if not group.count:
            raise ValueError(f'A{group.row} 分盒“{name}”没有可统计的商品，请检查调价和数量')
        print(f'{name}：调价和为{group.adjustment}，均价为{group.price}，分盒总价为{group.total:.2f}')
    return list(groups), orders
