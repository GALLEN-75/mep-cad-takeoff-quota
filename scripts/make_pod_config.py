# -*- coding: utf-8 -*-
"""生成裙房/地库图幅配置 pod_parking_sheets.json —— 薄封装，规则在 rules/pod_sheet_rules.json。

用法：
    python make_pod_config.py [--index ...] [--out ...] [--rules ...] [--project 项目名] [--list] [--check]

规则表改「文件名怎么归到单体/专业/楼层」与「算量取哪几张图、图例占位几个」；本脚本不再写死任何文件名。
"""
import os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import sheet_classify as SC   # noqa: E402


def main():
    SC.main()


if __name__ == "__main__":
    main()
