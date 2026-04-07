"""RMB amount conversion utilities."""

import cn2an


def num_to_rmb_upper(amount: float) -> str:
    """将浮点金额转换为人民币大写字符串"""
    return cn2an.an2cn(f"{amount:.2f}", "rmb")
