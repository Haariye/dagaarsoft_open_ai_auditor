from setuptools import setup, find_packages

setup(
    name="dagaarsoft_open_ai_auditor",
    version="0.1.0",
    description="AI financial statement auditor for ERPNext v15 and v16",
    author="DagaarSoft",
    packages=find_packages(),
    include_package_data=True,
    zip_safe=False,
    install_requires=["openpyxl>=3.0.0"],
)

