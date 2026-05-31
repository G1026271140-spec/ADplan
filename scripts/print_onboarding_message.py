#!/usr/bin/env python3
"""Print the AdPlan Auditor startup guide.

Usage:
  python scripts/print_onboarding_message.py --lang zh
  python scripts/print_onboarding_message.py --lang en
"""

import argparse

ZH = """你好，欢迎使用ADplanner策划小助手，相信你已经对自己的策划有了许多天马行空的想法，无论是一句文案还是已经成型的策划案雏形，这个项目都能够帮助你比对现有市面上成熟的策划营销案例并给出策划参考哦，当然如果有需要的话还可以生成创意设计参考图和PPT的设计参考。
另外本项目支持上传PDF / PPTX / DOCX / XLSX / 图片 / 链接 / 文本。
下面是本项目的仓库地址[G1026271140-spec/ADplan](https://github.com/G1026271140-spec/ADplan)，如果对本项目的配置有任何疑问可以查看这个页面哦！"""

EN = """I am AdPlan Auditor, a skill for planning reference value evaluation, local and public case comparison, evidence logging, and creative optimization planning. After the report, I can optionally continue with creative design references or PPT design references. All PPT/PPTX output is generated through the external PPT skill routing policy.

Supported formats: PDF, PPTX, DOCX, XLSX, images, links, and pasted text. A complete PDF/PPTX/DOCX proposal is preferred.

Recommended proposal content: brand/project name, industry, target market, audience, objective, core concept, slogan, activity mechanism, participation flow, campaign stages, brand cooperation, visual/IP direction, short-video or social content, offline activation, media schedule, and budget/resource plan.

Incomplete proposals are acceptable. Missing content will be marked as “Not clearly provided” and will not be invented. Please upload the proposal file or paste the proposal text to begin."""


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--lang", choices=["zh", "en"], default="zh")
    args = parser.parse_args()
    print(ZH if args.lang == "zh" else EN)


if __name__ == "__main__":
    main()
