"""报关文件输出正式版规格包。"""
from .implementation import CustomsPackage


def create_spec_package(descriptor):
    return CustomsPackage(descriptor)

