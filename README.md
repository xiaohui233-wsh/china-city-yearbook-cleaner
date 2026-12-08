# 城市统计年鉴数据整理

把《中国城市统计年鉴》地级及以上城市分表整理为可分析数据：自动发现输入文件、提取全部指标，按“地区编号 + 年”拼成不平衡面板宽表；全市与市辖区口径分别成列。

## 数据准备

1. 把年鉴 Excel 放到 `data/raw/`，可以任意层级、任意文件名。
2. 年份从路径中的 `20xx` 自动识别，年鉴第 y 版对应数据年 y-1。若识别不出，在 `config/year_map.csv` 中按 `关键词,年份` 补一行，关键词写文件路径中包含的片段。
3. `config/region_code.csv` 是地区编号映射（423 行、372 个编号），来源为 GB/T 2260 历史版本与 2023 年县以上行政区划代码，含现用名、旧名、简称、OCR 异写。改名沿用原编号；撤地设市、合并、撤销后旧编号独立保留，不并入承接地区。遇到新异写可直接追加一行。
4. `config/indicator_alias.csv` 用于统一跨年表名与指标名的异写；含义不同的指标不要映射成同一标准名。

`data/raw/` 与 `output/` 已加入 `.gitignore`，不会上传。

## 运行

```bash
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
python src/run_all.py                          # 全量
python src/run_all.py --years 2023 --limit 3   # 小样本试跑
python src/run_all.py --input "其他目录"        # 指定输入位置
```

## 输出

- `output/输入文件清单.xlsx`：每个输入文件的年份识别、地级表判定与处理状态。
- `output/tidy/年鉴数据_{版次年}.csv`：长表中间产物，保留原值、来源表与原表头。
- `output/指标字典.xlsx`：各年份实际出现的指标、单位与口径。
- `output/地区年_宽表.csv`：最终宽表，行键为地区编号 + 年，列名为 `表名_指标_口径`。
- `output/宽表数据字典.xlsx`：宽表每列的标准名、单位、首次年份与覆盖地区数。
- `output/检查报告.xlsx`：城市匹配、缺失统计、异常提示、宽表构建日志与输入清单。

## 许可证

本项目使用 [MIT License](LICENSE)。

