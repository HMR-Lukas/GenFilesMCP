"""Docker-only entry point for the LibreOffice child, using Debian's python3-seccomp."""
import errno
import os
import resource
import socket
import sys

import seccomp


def restrict():
    policy = seccomp.SyscallFilter(defaction=seccomp.ALLOW)
    policy.add_rule(seccomp.ERRNO(errno.EPERM), "socket",
                    seccomp.Arg(0, seccomp.NE, socket.AF_UNIX))
    policy.load()
    resource.setrlimit(resource.RLIMIT_FSIZE, (64 * 1024**2,) * 2)
    resource.setrlimit(resource.RLIMIT_CPU, (80, 85))


if __name__ == "__main__":
    restrict()
    os.execv(sys.argv[1], sys.argv[1:])
