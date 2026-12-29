"""Document desensitization 0.2.0: independent identity and literal-price choices."""
from .implementation import DocumentDesensitizationPackage

__version__ = '0.2.0'


def create_spec_package(descriptor):
    return DocumentDesensitizationPackage(descriptor)

