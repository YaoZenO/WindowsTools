# 无图形界面的 Linux 上真实渲染界面用（Docker）
#
# 构建： docker build -t windows-tools-test:1 dev
# 运行： docker run -d --name wt -v "<仓库路径>:/repo" -v "<临时目录>:/work" \
#            windows-tools-test:1 sleep 7200
# 然后在容器里跑 dev/shot.sh 或 dev/verify_ui.py
#
# 镜像里装的是 Debian 自带的 python3（3.11），只用来验证界面层与解析逻辑；
# 面向 Win7 的 3.8 语法约束靠 `python -m py_compile` + 人工复核，容器测不出来。
FROM debian:bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive LANG=C.UTF-8 LC_ALL=C.UTF-8

RUN apt-get update && apt-get install -y --no-install-recommends \
      python3 \
      python3-tk \
      xvfb \
      xauth \
      x11-apps \
      imagemagick \
      fonts-noto-cjk \
      fonts-wqy-zenhei \
      procps \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /work
CMD ["bash"]
