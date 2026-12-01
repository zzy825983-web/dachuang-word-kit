from datetime import datetime
from decimal import Decimal, InvalidOperation
import re


PROJECT_FIELDS = (
    "title", "level", "type", "discipline_primary", "discipline_secondary",
    "college", "major_class", "apply_date", "start_month", "end_month", "summary",
)

LEADER_FIELDS = ("name", "student_id", "phone", "gender", "ethnicity", "birth_month")

CATEGORIES = {
    "business": "1. 业务费", "equipment": "2. 仪器设备购置费",
    "trial": "3. 实验装置试制费", "materials": "4. 材料费",
}

PENDING = re.compile(r"待补充|待填写|待核实|未填写|\bTODO\b|\bTBD\b|\bXXX\b", re.I)

def money(value):
    if isinstance(value, bool) or not isinstance(value, (int, float, str, Decimal)):
        raise ValueError("须为非负金额，可用数字或十进制字符串")
    try:
        number = Decimal(str(value))
        if not number.is_finite() or number < 0 or number != number.quantize(Decimal("0.01")):
            raise ValueError("须为非负金额，最多两位小数")
    except (InvalidOperation, ValueError) as exc:
        raise ValueError("须为非负金额，最多两位小数") from exc
    return number

def money_text(value, blank_zero=False):
    number = money(value)
    if blank_zero and number == 0:
        return ""
    return format(number, "f").rstrip("0").rstrip(".") if "." in format(number, "f") else str(number)

def validate(data, final=False):
    """Structural/financial errors always fail; omissions become errors in final mode."""
    errors, warnings = [], []
    if not isinstance(data, dict):
        return ["project.json 顶层须为对象"], []
    if type(data.get("schema_version")) is not int or data["schema_version"] != 1:
        errors.append("schema_version 须为整数 1")
    missing = errors if final else warnings

    def text_fields(obj, fields, prefix):
        for key in fields:
            value = obj.get(key, "")
            if not isinstance(value, str):
                errors.append(f"{prefix}.{key} 须为字符串")
            elif not value.strip() or PENDING.search(value):
                missing.append(f"{prefix}.{key} 尚未填写完整")

    for key, fields in (("project", PROJECT_FIELDS), ("leader", LEADER_FIELDS)):
        if not isinstance(data.get(key), dict):
            errors.append(f"{key} 须为对象")
        else:
            text_fields(data[key], fields, key)
    for key, fields in (
        ("advisors", ("name", "unit", "title", "phone")),
        ("members", ("name", "student_id", "major_class", "college", "role")),
    ):
        if not isinstance(data.get(key), list):
            errors.append(f"{key} 须为数组")
        elif not data[key]:
            missing.append(f"{key} 至少填写一人")
        else:
            for i, person in enumerate(data[key]):
                if not isinstance(person, dict):
                    errors.append(f"{key}[{i}] 须为对象")
                else:
                    text_fields(person, fields, f"{key}[{i}]")
    project, leader = data.get("project", {}), data.get("leader", {})
    if isinstance(project, dict) and isinstance(leader, dict):
        for obj, key, fmt, prefix in (
            (project, "apply_date", "%Y-%m-%d", "project"),
            (project, "start_month", "%Y-%m", "project"),
            (project, "end_month", "%Y-%m", "project"),
            (leader, "birth_month", "%Y-%m", "leader"),
        ):
            value = obj.get(key)
            if isinstance(value, str) and value.strip() and not PENDING.search(value):
                try:
                    parsed = datetime.strptime(value, fmt)
                    if parsed.strftime(fmt) != value:
                        raise ValueError()
                except ValueError:
                    errors.append(f"{prefix}.{key} 日期格式应为 {fmt.replace('%Y','YYYY').replace('%m','MM').replace('%d','DD')}")
        start, end = project.get("start_month"), project.get("end_month")
        if all(isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}", v) for v in (start, end)) and start > end:
            errors.append("项目结束月份不得早于开始月份")
    members = data.get("members")
    if isinstance(members, list):
        ids = [p.get("student_id") for p in members if isinstance(p, dict)]
        complete = [s for s in ids if isinstance(s, str) and s and not PENDING.search(s)]
        if len(complete) != len(set(complete)):
            errors.append("members 存在重复学号")
        if isinstance(leader, dict) and leader.get("student_id") and not PENDING.search(str(leader["student_id"])):
            if leader["student_id"] not in ids:
                missing.append("members 应包含项目负责人")
    budget = data.get("budget")
    if not isinstance(budget, dict):
        errors.append("budget 须为对象")
        return errors, warnings
    totals = {}
    for key in ("total", "first_stage", "second_stage"):
        try:
            totals[key] = money(budget.get(key))
        except ValueError as exc:
            errors.append(f"budget.{key}: {exc}")
    items = budget.get("items")
    if not isinstance(items, list):
        errors.append("budget.items 须为数组（只填明细，不重复填分类小计）")
        return errors, warnings
    sums = {key: Decimal(0) for key in ("amount", "first_stage", "second_stage")}
    valid_amounts = True
    for i, item in enumerate(items):
        prefix = f"budget.items[{i}]"
        if not isinstance(item, dict):
            errors.append(f"{prefix} 须为对象")
            valid_amounts = False
            continue
        if not isinstance(item.get("category"), str) or item["category"] not in CATEGORIES:
            errors.append(f"{prefix}.category 须为 {', '.join(CATEGORIES)} 之一")
        text_fields(item, ("name",), prefix)
        if not isinstance(item.get("purpose", ""), str):
            errors.append(f"{prefix}.purpose 须为字符串")
        amounts = {}
        for key in sums:
            try:
                amounts[key] = money(item.get(key))
                sums[key] += amounts[key]
            except ValueError as exc:
                errors.append(f"{prefix}.{key}: {exc}")
                valid_amounts = False
        if len(amounts) == 3:
            if amounts["amount"] != amounts["first_stage"] + amounts["second_stage"]:
                errors.append(f"{prefix} 前、后阶段之和不等于该项金额")
            if amounts["amount"] > 0:
                text_fields(item, ("purpose",), prefix)
    if len(totals) == 3:
        if totals["total"] == 0:
            missing.append("申请经费总额尚为 0，请确认并填写预算")
        if totals["total"] != totals["first_stage"] + totals["second_stage"]:
            errors.append("budget 总额不等于前、后阶段合计")
        if valid_amounts:
            for key, item_key in (("total", "amount"), ("first_stage", "first_stage"), ("second_stage", "second_stage")):
                if totals[key] != sums[item_key]:
                    errors.append(f"budget.{key} 与明细合计不一致：{totals[key]} != {sums[item_key]}")
    return errors, warnings
