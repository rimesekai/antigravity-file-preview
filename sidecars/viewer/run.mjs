/**
 * Sidecar 极简自举启动器。
 * 宿主以当前文件所在目录为 cwd 拉起进程并注入 sidecar_sdk。
 */
try {
  const { startServer } = await import('../../dist/server.mjs');
  const { close } = await startServer();

  let shuttingDown = false;
  const handleSignal = async (signal) => {
    if (shuttingDown) return;
    shuttingDown = true;
    try {
      await close();
      process.exit(0);
    } catch (err) {
      console.error(`[file-preview] 收到 ${signal} 后关闭服务失败:`, err);
      process.exit(1);
    }
  };

  process.once('SIGINT', () => {
    void handleSignal('SIGINT');
  });
  process.once('SIGTERM', () => {
    void handleSignal('SIGTERM');
  });
} catch (error) {
  console.error('[file-preview] Sidecar 启动失败:', error);
  process.exit(1);
}
