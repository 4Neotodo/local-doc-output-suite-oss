"""出货前PL输出：在已确认PL上逐行补采购PO与工厂简称。"""
from .implementation import PreshipPLPackage


def create_spec_package(descriptor):
    return PreshipPLPackage(descriptor)
