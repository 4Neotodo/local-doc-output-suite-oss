"""购销合同和送货单（工厂开票）v0.4.3 规格包入口。"""
from __future__ import annotations

from .implementation import FactoryInvoiceContractPackage


def create_spec_package(descriptor):
    """创建并返回满足 Phase B 协议的规格包实例。"""
    return FactoryInvoiceContractPackage(descriptor)
