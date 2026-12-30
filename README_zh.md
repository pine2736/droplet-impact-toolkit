<h1 align="center">液滴撞击数据处理工具箱</h1>

<p align="center">从高速影像和力信号到无量纲结果，在一个窗口里完成</p>

<p align="center">
  <a href="#功能">功能</a> · <a href="#使用">使用</a> · <a href="#物理量定义">物理量定义</a> · <a href="README.md">English</a>
</p>

<p align="center"><img src="docs/demo.gif" width="800" alt="水滴落下、铺展、弹起，旁边同步画出实测的平板受力"></p>

<p align="center"><sub>水滴撞击超疏水平板，<i>We</i> ≈ 21。影像和力是同一工况下分别测得的。</sub></p>

液滴撞上平板，会推它两次：落下时一次，回缩并喷出射流时又一次。本工具从影像中量出液滴尺寸，从传感器信号中找出两个力峰，再把各次实验化为无量纲形式进行比较。最初为非牛顿液滴撞击的本科毕业设计编写。

## 功能

**液滴尺寸。** 以针头为比例尺，按轮廓量出接触前每一帧的两个轴，也可以手动画线。

<p align="center"><img src="docs/size.png" width="760" alt="下落液滴的两个轴，以及两轴随时间的变化"></p>

**抠图。** 去掉背景和针头，保留液滴中间的亮窗，存成透明 PNG 或排成一张图。方法是阈值分割加边缘透明度，因此要求背光均匀。

<p align="center"><img src="docs/cutout.png" width="760" alt="一次撞击从下落到弹起的十张抠图"></p>

**力峰。** 自动定位记录中的撞击，扣除基线、滤波，标出接触时刻和两个峰。每个标记都可以对照影像手动调整。

<p align="center"><img src="docs/force.png" width="760" alt="力信号页面：左侧为影像，右侧为原始和滤波后的力曲线及两个峰"></p>

**比较。** 所有实验以无量纲形式画出，给出重复实验的均值和标准差。流体物性可以事后修改，数据可导出到 Excel 或 Origin。

<p align="center"><img src="docs/compare.png" width="600" alt="两个力峰随韦伯数的变化，以及五个韦伯数下的力曲线"></p>

## 使用

```bash
pip install -e .
python -m zipfile -e examples/water.zip examples
python -m droplet app examples/water
```

在 Ubuntu 上，Qt 还需要 `sudo apt install libxcb-cursor0`。

空格播放，方向键逐帧，Ctrl+滚轮缩放。其中两步也可以用命令行处理整个文件夹：

```bash
python -m droplet cutout examples/water/images/water_0.782 --strip strip.png --every 8
python -m droplet peaks examples/water/force -o summary.xlsx
```

[`examples/`](examples/) 中是水滴的实测数据：两段影像和 27 条力信号。其他数据按同样的结构存放：

| 文件夹 | 内容 | 命名 |
|---|---|---|
| `images/` | 每段影像一个子文件夹 | `流体_U0`，如 `water_0.782` |
| `force/` | CSV 文件，两列为时间 (s) 和信号 (V) | `流体_D0_U0_编号`，如 `water_2.42_0.782_run1.csv` |

*D*<sub>0</sub> 单位为 mm，*U*<sub>0</sub> 单位为 m/s。流体物性在 [`physics.py`](droplet/physics.py) 中设置，传感器标定系数在 [`signal.py`](droplet/signal.py) 中设置。低通滤波默认 2 kHz，第二峰很尖时需要调高。

## 物理量定义

| 物理量 | 定义 |
|---|---|
| 等效直径 | *D*<sub>0</sub> = (*D*<sub>h</sub>² *D*<sub>v</sub>)<sup>1/3</sup> |
| 韦伯数 | *We* = *ρU*<sub>0</sub>²*D*<sub>0</sub> / *σ* |
| 无量纲力 | *F*\* = *F* / (*ρU*<sub>0</sub>²*D*<sub>0</sub>²) |
| 惯性时间 | *τ*<sub>ρ</sub> = *D*<sub>0</sub> / *U*<sub>0</sub> |
| 毛细时间 | *τ*<sub>γ</sub> = (*ρD*<sub>0</sub>³ / *σ*)<sup>1/2</sup> |

测试：`python -m pytest`
