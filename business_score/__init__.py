# -*- coding: utf-8 -*-
def __getattr__(name):
    if name == "BusinessScoreClient":
        from .client import BusinessScoreClient
        return BusinessScoreClient
    raise AttributeError(name)

__all__ = ["BusinessScoreClient"]
