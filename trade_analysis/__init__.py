"""
交易分析板块
"""

from .client import TradeAnalysisClient
from .detail_client import TradeDetailClient, TABLE_SPECS
from .excel_generator import ExcelGenerator, generate_report

__all__ = ["TradeAnalysisClient", "TradeDetailClient", "TABLE_SPECS", "ExcelGenerator", "generate_report"]