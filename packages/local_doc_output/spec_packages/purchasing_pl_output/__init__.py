"""采购用PL输出。"""
from .implementation import PurchasingPL, validate_state_compatibility_v1


def create_spec_package(descriptor):
    return PurchasingPL(descriptor)
