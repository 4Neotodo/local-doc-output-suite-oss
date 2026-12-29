"""Carry explicit historical-PL roles into extraction and bounded review."""
import json


def historical_guidance(package, materials):
    roles = getattr(package, "_source_roles", {})
    names = [m.source_name for m in materials
             if roles.get(m.source_name) == "historical_packing_lists"]
    if not names:
        return ""
    return (
        "\nHISTORICAL_PL_SOURCES " + json.dumps(names, ensure_ascii=False)
        + "\n上述文件由用户明确选择为本次历史PL输入，角色不是根据文件名推测。"
        "其标题或工作表名即使写Invoice，或发票/箱单同一sheet，其包装栏仍是有效PL来源。"
        "逐行识别可读每箱数量、实际箱数、净毛重、材积及包装组，不能以不是工厂箱单为由返回空行或要求另补文件。"
        "PL数量若没有独立列，可依据明确每箱数量乘实际箱数计算；历史发票商品数量、价格、费用和金额不得替代本次PI。"
        "没有尺寸/托数/托重不反推或编造；明确逐行材积可按source_group保留。辅助金额测算页不作为第二套包装明细。"
        "历史PL所有真实商品行均须保留，包括明确零箱/零件及当前PI没有的产品；不能按当前PI行数或匹配结果筛选历史明细。"
        "包装区原公式及缓存逐项读取，原件明确的零保持0；不能用本次PI数量补算历史箱数、数量或重量。"
        "没有明确尺寸证据时，不能把材积公式中未声明含义的乘数猜作长宽高；采用本行来源材积，volume_basis为source_group。"
        "factory_results只是包装来源的响应容器名称，历史PL同样必须按source_name返回一个对象及其全部真实包装行。"
    )
