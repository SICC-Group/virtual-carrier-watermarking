from importlib import import_module


__all__ = [
    "WatermarkConfig",
    "extract_zero_watermark",
    "generate_original_watermark_bits",
    "generate_zero_watermark",
]


def __getattr__(name):
    if name not in __all__:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    module = import_module(".watermark_8", __name__)
    return getattr(module, name)
