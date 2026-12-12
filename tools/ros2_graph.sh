#!/bin/bash
# Lv5 check (runs inside WSL): what do the ROS 2 graph tools see of Excel?
#   bash ros2_graph.sh SECONDS [NODE]      (NODE = excel / word)
SEC=${1:-12}
NODE=${2:-excel}
source /opt/ros/*/setup.bash
export ROS_STATIC_PEERS=${ROS_STATIC_PEERS:-127.0.0.1}
sleep 2
echo "--- ros2 node list"
ros2 node list --no-daemon --spin-time 4
echo "--- ros2 node info /$NODE"
ros2 node info /$NODE --no-daemon --spin-time 4 2>&1 | head -20
echo "--- ros2 topic info -v /turtle1/pose (Lv6: type hash)"
ros2 topic info -v /turtle1/pose --no-daemon --spin-time 4 2>&1 | grep -E 'Type:|Topic type hash|Node name|Endpoint type|GID|^$' | head -12
