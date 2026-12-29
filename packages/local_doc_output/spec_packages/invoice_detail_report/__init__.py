"""Invoice 最终版累计明细包。"""
from .implementation import InvoiceDetailPackage, validate_state_compatibility_v1


def create_spec_package(descriptor):
    return InvoiceDetailPackage(descriptor)
