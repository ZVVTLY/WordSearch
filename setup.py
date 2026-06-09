from setuptools import setup, find_packages

setup(
    name="wordsearch",
    version="1.0.0",
    description="Поиск ключевого слова во всех файлах указанных директорий",
    author="",
    py_modules=["wordsearch"],
    python_requires=">=3.8",
    install_requires=[
        "openpyxl>=3.0.0",
        "xlrd>=2.0.0",
        "PyPDF2>=3.0.0",
        "pdfplumber>=0.6.0",
        "Pillow>=9.0.0",
        "pytesseract>=0.3.0",
        "rarfile>=4.0",
    ],
    entry_points={
        "console_scripts": [
            "wordsearch=wordsearch:main",
        ],
    },
)
