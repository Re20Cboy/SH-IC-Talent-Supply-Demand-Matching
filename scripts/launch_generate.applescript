on run
  set appPath to POSIX path of (path to me)
  set projectRoot to do shell script "/bin/cd " & quoted form of appPath & " && /bin/cd .. && /bin/pwd -P"
  set launcherPath to projectRoot & "/scripts/launch_generate.sh"
  do shell script "/usr/bin/nohup " & quoted form of launcherPath & " >/dev/null 2>&1 &"
end run
