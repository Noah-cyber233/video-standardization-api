# MP4 视频标准化异步接口（Ubuntu / ZIP_STORED）

部署与接口调用参见《接口对接文档.md》。这是独立 FastAPI 服务，保留 POST 提交、GET 查询、DELETE 取消、GET 下载四个接口。结果 ZIP 使用 ZIP_STORED 不压缩。

文件：video_metadata.py（原标准化解析），video_api_async.py（异步 API），requirements.txt（依赖），接口对接文档.md。

启动前：创建 venv，安装依赖，并设置 VIDEO_API_WORK_ROOT 和 VIDEO_API_ALLOWED_ROOT；默认值在当前用户家目录的 video_standardization/tasks 和 data。服务默认命令见接口文档。
