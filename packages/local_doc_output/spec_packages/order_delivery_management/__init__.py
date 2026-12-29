"""订单交期管理规格包的共享加载入口。"""
from .implementation import OrderDeliveryPackage, validate_state_compatibility_v1


def create_spec_package(descriptor):
    return OrderDeliveryPackage(descriptor)
