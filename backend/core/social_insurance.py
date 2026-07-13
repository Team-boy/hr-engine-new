"""社保分类与服务费计算"""

def classify_ss_type(ss_type: str) -> tuple[str, int]:
    """社保类型 → (分类, 服务费/人/月)"""
    if not ss_type:
        return '未分类', 0
    if '南通社保' in ss_type or '江苏社保' in ss_type:
        return '五险', 85
    elif '单工伤' in ss_type:
        return '单工伤', 300
    elif '商保' in ss_type:
        return '商保', 110
    elif '不缴纳' in ss_type:
        return '不缴纳', 0
    return '未分类', 0

def parse_id_info(id_num: str) -> tuple[str, int]:
    """从身份证号提取性别和年龄(截至2025年)"""
    s = str(id_num or '')
    if len(s) < 17:
        return '', 0
    try:
        birth_y = int(s[6:10])
        birth_m = int(s[10:12])
        gender = '男' if int(s[16]) % 2 == 1 else '女'
        age = 2025 - birth_y - (1 if birth_m > 1 else 0)
        return gender, age
    except (ValueError, IndexError):
        return '', 0

def compute_service_fees(employees: list, config: dict) -> dict:
    """计算全员服务费和三张付款通知金额"""
    tax_rate = 0.06
    mgmt_fee_per = 40  # 工资管理费/人(仅五险)

    counts = {'单工伤': 0, '商保': 0, '五险': 0, '不缴纳': 0, '未分类': 0}
    fees = {'单工伤': 0, '商保': 0, '五险': 0, '不缴纳': 0, '未分类': 0}
    details = []

    for emp in employees:
        cat, fee = classify_ss_type(emp.get('ss_type', ''))
        gender, age = parse_id_info(emp.get('id_number', ''))
        retired = (gender == '男' and age > 60) or (gender == '女' and age > 50)
        counts[cat] += 1
        fees[cat] += fee
        details.append({
            'name': emp['name'], 'ss_type': emp.get('ss_type', ''),
            'category': cat, 'fee': fee,
            'gender': gender, 'age': age, 'retired': retired,
        })

    total_taxable = sum(e.get('taxable', 0) for e in employees)
    total_real_pay = sum(e.get('real_pay', 0) for e in employees)

    # ① 工资付款通知
    wage_mgmt = counts['五险'] * mgmt_fee_per
    wage_subtotal = total_taxable + wage_mgmt
    wage_tax = round(wage_subtotal * tax_rate, 2)
    wage_total = round(wage_subtotal + wage_tax, 2)

    # ② 社保付款通知
    ss_fee = fees['单工伤'] + fees['商保']
    ss_tax = round(ss_fee * tax_rate, 2)
    ss_total = round(ss_fee + ss_tax, 2)

    # ③ 五险付款通知
    wx_fee = fees['五险']
    wx_tax = round(wx_fee * tax_rate, 2)
    wx_total = round(wx_fee + wx_tax, 2)

    # 内部三联单
    internal_transfer = total_real_pay
    internal_invoice = round(total_real_pay * 1.06, 2)

    return {
        'counts': counts,
        'fees': fees,
        'details': details,
        'notices': {
            'wage': {
                'salary': total_taxable, 'mgmt_fee': wage_mgmt,
                'tax_fee': wage_tax, 'total': wage_total,
                'mgmt_count': counts['五险'], 'mgmt_unit': mgmt_fee_per,
            },
            'social': {
                'gongshang_fee': fees['单工伤'], 'gongshang_count': counts['单工伤'],
                'shangbao_fee': fees['商保'], 'shangbao_count': counts['商保'],
                'zero_count': counts['不缴纳'],
                'service_fee': ss_fee, 'tax_fee': ss_tax, 'total': ss_total,
            },
            'wuxian': {
                'service_fee': wx_fee, 'count': counts['五险'],
                'tax_fee': wx_tax, 'total': wx_total,
            },
        },
        'internal': {
            'transfer': internal_transfer,
            'invoice': internal_invoice,
            'payout': total_real_pay,
        },
        'grand_total': round(wage_total + ss_total + wx_total, 2),
    }
