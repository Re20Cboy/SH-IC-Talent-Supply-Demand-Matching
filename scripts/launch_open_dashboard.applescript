on run
  set appPath to POSIX path of (path to me)
  set projectRoot to do shell script "/bin/cd " & quoted form of appPath & " && /bin/cd .. && /bin/pwd -P"
  set launcherPath to projectRoot & "/scripts/launch_open_dashboard.sh"
  do shell script quoted form of launcherPath
end run
