#!/bin/bash
# Lv4 check (runs inside WSL): receive /turtle1/pose from Excel while driving it in a circle.
#   bash ros2_echo.sh SECONDS [ANGULAR_Z]
SEC=${1:-20}
source /opt/ros/*/setup.bash
export ROS_STATIC_PEERS=${ROS_STATIC_PEERS:-127.0.0.1}
python3 "$(dirname "$0")/pose_listener.py" "$SEC" ${2:+"$2"}
