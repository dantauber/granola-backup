/*
 * Launcher for "Granola Backup.app".
 *
 * macOS grants Full Disk Access to this app, and processes it starts inherit
 * that access. It runs exactly one fixed script, so the permission is not
 * shared with other Python scripts.
 *
 * The script runs as a child process (not via exec) so the app stays the
 * "responsible process" that macOS checks permissions against.
 */
#include <errno.h>
#include <spawn.h>
#include <stdio.h>
#include <string.h>
#include <sys/wait.h>

#define PYTHON "/usr/bin/python3"

/* Full path to backup.py, set by build.sh. */
#ifndef SCRIPT
#error "SCRIPT is not set; build with launcher/build.sh"
#endif

extern char **environ;

int main(void) {
    char *argv[] = {PYTHON, SCRIPT, NULL};
    pid_t pid;
    int rc = posix_spawn(&pid, PYTHON, NULL, NULL, argv, environ);
    if (rc != 0) {
        fprintf(stderr, "Granola Backup: could not start %s: %s\n", PYTHON, strerror(rc));
        return 1;
    }
    int status;
    while (waitpid(pid, &status, 0) < 0) {
        if (errno != EINTR) {
            perror("Granola Backup: waitpid");
            return 1;
        }
    }
    return WIFEXITED(status) ? WEXITSTATUS(status) : 1;
}
