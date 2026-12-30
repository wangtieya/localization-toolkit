import glob
import os
import shutil
import sys

from faster_whisper import WhisperModel


def find_mp4_files(path):
    """返回路径下所有 MP4 文件的绝对路径列表"""
    path = os.path.abspath(os.path.expanduser(path))

    if os.path.isdir(path):
        mp4_files = sorted(glob.glob(os.path.join(path, "*.mp4")))
        if not mp4_files:
            print(f"目录中没有找到 MP4 文件：{path}")
        return mp4_files

    if os.path.isfile(path):
        if path.lower().endswith(".mp4"):
            return [path]
        print("输入的文件不是 MP4 格式，请检查！")
        return []

    print(f"路径不存在：{path}")
    return []


def format_time(seconds):
    hours = int(seconds // 3600)
    minutes = int((seconds % 3600) // 60)
    seconds = seconds % 60
    milliseconds = int((seconds - int(seconds)) * 1000)
    return f"{hours:02}:{minutes:02}:{int(seconds):02},{milliseconds:03}"


def process_video(input_video, model):
    video_dir = os.path.dirname(os.path.abspath(input_video))
    base_name = os.path.splitext(os.path.basename(input_video))[0]

    srt_file = os.path.join(video_dir, base_name + ".srt")
    output_folder = os.path.join(video_dir, base_name)

    print(f"\n========== 开始处理：{os.path.basename(input_video)} ==========")

    print("转录音频中（faster-whisper）...")
    try:
        # faster-whisper 直接读取 MP4，不需要提前提取 WAV
        segments, info = model.transcribe(
            input_video,
            language="en",
            task="transcribe",
            beam_size=5,
            vad_filter=True,      # 启用 VAD，跳过静音段，更快更干净
        )

        with open(srt_file, "w", encoding="utf-8") as f:
            for i, segment in enumerate(segments):
                start = segment.start
                end = segment.end
                text = segment.text.strip()

                f.write(f"{i + 1}\n")
                f.write(f"{format_time(start)} --> {format_time(end)}\n")
                f.write(f"{text}\n\n")

        print(f"SRT 文件已生成：{srt_file}")
    except Exception as e:
        print(f"转录失败：{input_video}\n{e}")
        return False

    # 整理文件到同名文件夹
    os.makedirs(output_folder, exist_ok=True)
    shutil.move(input_video, os.path.join(output_folder, os.path.basename(input_video)))
    shutil.move(srt_file, os.path.join(output_folder, os.path.basename(srt_file)))
    print(f"所有文件已整理到文件夹：{output_folder}")

    return True


def main():
    input_path = input("请输入文件夹路径（将处理该文件夹下所有 MP4）：").strip().strip('"')

    if not input_path:
        print("未输入路径，程序退出。")
        sys.exit(1)

    mp4_files = find_mp4_files(input_path)
    if not mp4_files:
        sys.exit(1)

    print(f"共找到 {len(mp4_files)} 个 MP4 文件：")
    for f in mp4_files:
        print(f"  - {f}")

    # CPU 上使用 int8，速度和显存/内存占用都很友好
    # 想更快可以改成 "base"；想更准可以改成 "medium"
    print("\n加载 faster-whisper 模型（small, int8）...")
    model = WhisperModel(
        "small",
        device="cpu",
        compute_type="int8",
        cpu_threads=os.cpu_count(),
    )

    success_count = 0
    fail_count = 0

    for idx, video in enumerate(mp4_files, start=1):
        print(f"\n【{idx}/{len(mp4_files)}】")
        try:
            if process_video(video, model):
                success_count += 1
            else:
                fail_count += 1
        except Exception as e:
            fail_count += 1
            print(f"处理失败：{video}\n{e}")

    print("\n========== 处理完成 ==========")
    print(f"成功：{success_count} 个")
    print(f"失败：{fail_count} 个")


if __name__ == "__main__":
    main()