# Cold Box and Cryogenic Tank Insulation Analysis

用于分析冷箱及低温储罐外表面温度场、热流密度和异常漏热点的 MATLAB 工具。程序读取 Excel 测点模板，重构二维/三维表面分布，并输出结果工作簿和 PNG 图像。

## 功能

- 冷箱 North、South、East、West、Top 五个外表面分析
- 储罐 Shell 和 Roof 外表面分析
- 外表面换热法与等效导热法两套热流结果
- 基于稳健统计量和低温阈值的异常冷斑识别
- 漏热量、理论等效蒸发量和年化产品损失估算
- 二维展开图、三维云图和汇总图自动导出
- 输入列、参数范围、坐标边界、重复点和共线点校验

## 文件

| 文件 | 说明 |
| --- | --- |
| `coldbox_tank_insulation_analysis_commented.m` | 完整注释版 MATLAB 主程序 |
| `coldbox_tank_insulation_input.xlsx` | 输入说明、示例参数和测点模板 |

## 环境要求

- MATLAB R2020a 或更高版本
- 无需 REFPROP
- 本项目未声明额外 MATLAB Toolbox 依赖

## 快速开始

1. 下载或克隆本仓库。
2. 在 `coldbox_tank_insulation_input.xlsx` 中替换示例数据：
   - `Parameters`：设备几何、环境及绝热参数；
   - `ColdBox_Points`：冷箱表面测温点；
   - `Tank_Points`：储罐筒体和罐顶测温点。
3. 在 MATLAB 中把当前文件夹切换到仓库目录。
4. 运行：

```matlab
coldbox_tank_insulation_analysis_commented
```

也可以传入其他 Excel 文件：

```matlab
coldbox_tank_insulation_analysis_commented('D:\data\coldbox_tank_insulation_input.xlsx')
```

结果将写入输入 Excel 所在目录下的 `analysis_results/`，包括：

- `insulation_analysis_results.xlsx`
- 温度场、主热流场及异常区域 PNG 图像
- 多设备关键指标汇总图

## 计算方法概览

外表面换热法：

```text
q_surface = h (T_ambient - T_surface)
          + ε σ (T_surrounding,K^4 - T_surface,K^4)
```

等效导热法对平壁采用 `k_app (T_surface - T_cold) / δ`；储罐圆柱筒体采用圆柱导热热阻。两套结果分别保留，`PrimaryMethod` 仅选择主结果，不对两者取平均。

## 计算边界与免责声明

- 本程序重构设备外表面温度场，不是内部流体温度场。
- 冷箱不包含底面；储罐不包含罐底、基础及不可见支撑热桥。
- 输出漏热量仅对应纳入测量的表面，不能直接视为整台设备总漏热。
- 蒸发量是假定相关漏热全部用于液体汽化得到的理论等效值，不等同于实际放散量。
- 示例数据仅用于演示。工程结论应结合仪器校准、现场工况、结构图纸和专业复核。

## License

MIT License，详见 [LICENSE](LICENSE)。
