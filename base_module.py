from abc import ABC, abstractmethod
from pathlib import Path
import customtkinter as ctk


class BaseExcelModule(ABC):
    """Tüm Excel işleme modülleri için ortak temel sınıf."""

    name: str = "Adsız Modül"
    description: str = ""

    @abstractmethod
    def build_ui(self, parent: ctk.CTkFrame, log_callback) -> None:
        """Modüle özel arayüz bileşenlerini çizer."""
        pass

    