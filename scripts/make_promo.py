"""Rebuild the 54 s promo from real Office / OfficeGit captures and the project's existing audio."""
import os
from pathlib import Path
import subprocess
import shutil

ROOT = Path(__file__).resolve().parents[1]
os.chdir(ROOT)
ffmpeg = shutil.which("ffmpeg")
if not ffmpeg:
    import imageio_ffmpeg
    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()

scenes = [
    ("excelgit-diff", "OfficeGit", "这张表，平均数怎么变成了中位数？", "打开版本对比，找到 D11。左边是初稿，右边是当前公式。", "58e0bd"),
    ("excelgit-window", "ExcelGit", "先看正在编辑的工作簿", r"选中 D11，公式栏显示 MEDIAN(D2\:D9)。这份台账使用演示数据。", "58e0bd"),
    ("excelgit-diff", "ExcelGit", "两处新增，五处修改", "D9 从 92.1 改成 93.6，D11 和 E11 的统计公式也变了。", "58e0bd"),
    ("pptgit-window", "PPTGit", "汇报从一页变成了三页", "封面之后，新增了方法页和应力应变曲线。", "ff996c"),
    ("pptgit-diff", "PPTGit", "哪一页是后来加的？", "点选第 2 页。初稿中没有这一页，右侧列出了新增文字。", "ff996c"),
    ("visiogit-window", "VisioGit", "流程图也有版本历史", "这次修改调整了数据分组，并增加了一个检查步骤。", "89b5ff"),
    ("visiogit-diff", "VisioGit", "对照同一个节点的两个版本", "节点 2 从随机划分改为按 MixID 分组。下方可以核对两版原文。", "89b5ff"),
    ("wordgit-window", "WordGit", "写论文时，在 Word 里用 WordGit", "感谢 QTH1225 / WordGit 及贡献者。完整包内含原版安装程序和对应源码。", "89b5ff"),
    ("setup-wizard", "OfficeGit", "解压完整 ZIP，运行 Install.cmd", "单独的 EXE 安装 PPTGit、ExcelGit 和 VisioGit。完整 ZIP 另含 WordGit。", "58e0bd"),
]
temp = Path("bin/promo")
temp.mkdir(parents=True, exist_ok=True)
def run(*args):
    subprocess.run([ffmpeg, "-loglevel", "error", "-y", *args],check=True)
def caption(value,x,y,size,color="f5f6f8",bold=True):
    font = "msyhbd" if bold else "msyh"
    return f"drawtext=fontfile='C\\:/Windows/Fonts/{font}.ttc':text='{value}':x={x}:y={y}:fontsize={size}:fontcolor=0x{color}"
for i,(asset,brand,title,sub,color) in enumerate(scenes):
    width = 880 if i==8 else (1380 if asset.endswith("window") else 1520)
    chain = [
        "drawbox=x=110:y=57:w=9:h=36:color=0x"+color+":t=fill",
        caption(brand,140,55,36,color),
        caption("WINDOWS    /    "+str(i+1).zfill(2)+"   OF   09",1490,60,25,"aab7cc"),
        caption(title,106,115,60),
        caption(sub,110,980,33,"d3deed",False),
        "drawbox=x=0:y=1072:w=1920:h=8:color=0x29374a:t=fill",
        "drawbox=x=0:y=1072:w="+str(round(1920*(i+1)/9))+":h=8:color=0x"+color+":t=fill",
    ]
    if i==8:
        width=780
        chain.extend([caption("OfficeGit",1060,415,80,color),
                      caption("github.com/Marvin-LiJunZan/OfficeGit",1062,545,32),
                      caption("安装提示词见 INSTALL_PROMPT.md",1062,622,32,"c3d2e8",False)])
    x="180" if i==8 else "(W-w)/2"
    filters=f"[1:v]scale={width}:-2:flags=lanczos[screen];[0:v][screen]overlay=x={x}:y='574-h/2+42*exp(-10*t)':format=auto,"+",".join(chain)+",fade=t=in:d=0.22,fade=t=out:st=5.78:d=0.22,format=yuv420p"
    output=temp/f"{i}.mp4"
    run("-f","lavfi","-i","color=c=0x101c30:s=1920x1080:r=30:d=6","-i",f"docs/assets/real-{asset}.png",
        "-filter_complex",filters,"-frames:v","180","-c:v","libx264","-threads","4","-preset","veryfast","-crf","15",str(output))
    print(brand,asset,flush=True)
(temp/"clips.txt").write_text("".join(f"file '{i}.mp4'\n" for i in range(len(scenes))),encoding="ascii")
video="promo/OfficeGit-Bilibili-Promo-1080p.mp4"
run("-f","concat","-safe","0","-i",str(temp/"clips.txt"),"-i","promo/officegit-original.m4a",
    "-map","0:v","-map","1:a","-c","copy","-movflags","+faststart","-t","54",video)
run("-ss","2","-i",video,"-frames:v","1","promo/OfficeGit-Bilibili-Cover.png")
