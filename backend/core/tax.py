"""个税计算引擎 — 累计预扣法"""
from decimal import Decimal, ROUND_HALF_UP

TAX_BRACKETS = [
    (36000, 0.03, 0), (144000, 0.10, 2520), (300000, 0.20, 16920),
    (420000, 0.25, 31920), (660000, 0.30, 52920), (960000, 0.35, 85920),
    (float('inf'), 0.45, 181920),
]

def calc_cumulative_tax(taxable_income: float) -> tuple[float, float, float]:
    """根据累计应纳税所得额查表，返回 (税率, 速算扣除数, 应缴税额)"""
    if taxable_income <= 0:
        return 0, 0, 0
    for bracket, rate, quick_ded in TAX_BRACKETS:
        if taxable_income <= bracket:
            tax = Decimal(str(taxable_income)) * Decimal(str(rate)) - Decimal(str(quick_ded))
            tax = float(tax.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
            return rate, quick_ded, max(tax, 0)
    return 0.45, 181920, 0

def fmt_rate(rate: float) -> str:
    return "0%" if rate == 0 else f"{int(rate * 100)}%"

def compute_monthly_tax(
    taxable: float,
    month_num: int,
    prev_cum_taxable: float,
    prev_cum_paid: float,
    monthly_special_ded: float,
    prev_cum_special_ded: float = 0,
    prev_monthly_special_ded: float = 0,
) -> dict:
    """计算单人单月个税，返回完整的6步推导

    本项目中 taxable 为“当月应税工资”（输入表里的应税工资列），累计预扣按中国累计预扣预缴规则计算：

    本期应预扣预缴税额 = (累计预扣应纳税所得额 × 税率 - 速算扣除数) - 已预扣预缴税额

    其中：
    - 累计基本减除费用 = 5000 × month_num
    - monthly_special_ded 为当月Excel读入的月专项合计；
      累计专项附加扣除 = 上月累计专项附加扣除 + 当月月专项合计
    """
    cum_taxable = prev_cum_taxable + taxable
    prev_month_num = max(month_num - 1, 0)
    cum_basic_ded = 5000 * month_num
    # 累计专项附加扣除：按各月Excel读入的月专项合计逐月累加
    monthly_special_ded = monthly_special_ded or 0
    prev_cum_special_ded = prev_cum_special_ded or 0
    prev_monthly_special_ded = prev_monthly_special_ded or 0
    cum_special_ded = prev_cum_special_ded + monthly_special_ded
    cum_taxable_income = max(cum_taxable - cum_basic_ded - cum_special_ded, 0)
    rate, quick_ded, cum_tax_due = calc_cumulative_tax(cum_taxable_income)
    cum_paid = prev_cum_paid
    raw_system_tax = round(cum_tax_due - cum_paid, 2)

    special_ded_changed = prev_month_num > 0 and abs(monthly_special_ded - prev_monthly_special_ded) > 0.01

    # Negative tax caused only by the cumulative 5000 basic deduction should not
    # create a refund in the current month. Refunds are allowed only when the
    # employee's special deduction changes and reflows prior months.
    if raw_system_tax < 0 and not special_ded_changed:
        system_tax = 0.0
        negative_tax_reason = 'basic_deduction_floor'
    else:
        system_tax = raw_system_tax
        negative_tax_reason = 'special_deduction_adjustment' if raw_system_tax < 0 else ''

    return {
        'taxable': taxable,
        'month_num': month_num,
        'prev_month_num': prev_month_num,
        'prev_cum_taxable': prev_cum_taxable,
        'cum_taxable': cum_taxable,
        'cum_basic_ded': cum_basic_ded,
        'monthly_ded': monthly_special_ded,
        'prev_monthly_ded': prev_monthly_special_ded,
        'special_ded_changed': special_ded_changed,
        'cum_special_ded': cum_special_ded,
        'cum_taxable_income': cum_taxable_income,
        'rate': rate,
        'rate_str': fmt_rate(rate),
        'quick_ded': quick_ded,
        'cum_tax_due': cum_tax_due,
        'cum_paid': cum_paid,
        'raw_system_tax': raw_system_tax,
        'negative_tax_reason': negative_tax_reason,
        'system_tax': system_tax,
    }
