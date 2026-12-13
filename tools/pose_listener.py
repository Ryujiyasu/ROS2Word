"""Lv4 check on the real ROS 2 side: subscribe /turtle1/pose (RELIABLE) and drive /turtle1/cmd_vel.
usage (inside WSL): python3 pose_listener.py SECONDS [ANGULAR_Z]   (default 0.9; smaller = bigger circle)
(Used instead of `ros2 topic echo`, which waits on the ros2 daemon.)"""
import sys, time
import rclpy
from rclpy.qos import QoSProfile, ReliabilityPolicy
from geometry_msgs.msg import Twist
try:
    from turtlesim_msgs.msg import Pose          # Jazzy and later
except ImportError:
    from turtlesim.msg import Pose               # Humble

sec = float(sys.argv[1]) if len(sys.argv) > 1 else 20
az = float(sys.argv[2]) if len(sys.argv) > 2 else 0.9
rclpy.init()
node = rclpy.create_node('pose_listener')
got = []
node.create_subscription(Pose, '/turtle1/pose', got.append,
                         QoSProfile(depth=50, reliability=ReliabilityPolicy.RELIABLE))
pub = node.create_publisher(Twist, '/turtle1/cmd_vel', 10)
cmd = Twist(); cmd.linear.x = 1.0; cmd.angular.z = az
end = time.time() + sec
nxt = 0
while time.time() < end:
    if time.time() >= nxt:
        pub.publish(cmd); nxt = time.time() + 0.1
    rclpy.spin_once(node, timeout_sec=0.02)
print(f'[pose] received {len(got)} samples')
for p in got[:2] + got[-2:]:
    print(f'[pose] x={p.x:.3f} y={p.y:.3f} theta={p.theta:.3f} v={p.linear_velocity:.2f} w={p.angular_velocity:.2f}')
print('[graph] nodes', node.get_node_names_and_namespaces())
node.destroy_node(); rclpy.shutdown()
