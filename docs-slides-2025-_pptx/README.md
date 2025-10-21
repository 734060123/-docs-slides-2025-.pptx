# 实验室电解质检查——检验科与危急值（PPTX）

本目录包含用于检验科内部培训的PPT交付件：

- 文件名：实验室电解质检查_检验科与危急值_v1.pptx
- 页数：约25页（含封面、目录、流程图、危急值阈值表、≥2个病例演练、参考文献）
- 单位：mmol/L（中国大陆常用），可按院内参考区间调整

生成方式

- 源脚本：scripts/generate_electrolytes_ppt.py（使用 python-pptx 自动生成）
- 快速生成（需 Python3）：
  1) 创建虚拟环境并安装依赖
     python3 -m venv .venv
     .venv/bin/pip install python-pptx
  2) 生成PPTX
     .venv/bin/python scripts/generate_electrolytes_ppt.py

说明

- 危急值阈值按行业/院内制度可调，脚本内已留示例。
- 流程图为示意，实际闭环时限（如≤30分钟）可按院内制度修改。
- 若有院内模板/Logo/配色，可在脚本中进一步美化或导入模板。
