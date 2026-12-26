#include <stddef.h>
#include <string.h>
#include "zlsx.h"

_Static_assert(sizeof(zlsx_prune_report_v1) == 40, "prune report size");
_Static_assert(offsetof(zlsx_prune_report_v1, fresh) == 24, "fresh offset");

int main(int argc, char **argv) {
    return argc != 2 || strcmp(zlsx_version_string(), argv[1]) != 0;
}
