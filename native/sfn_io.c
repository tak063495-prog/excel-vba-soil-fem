/* Fast buffered CSV checkpoint writers for soilfem_native_x64.dll (Phase 4B).
 * Exact format compatibility with VBA FEMIoWriteNode, FEMIoWriteGauss,
 * FEMIoWriteDofLock, and PlasticLogWrite (CRLF, exact precision & headers).
 * SPDX-License-Identifier: Apache-2.0 */
#define _CRT_SECURE_NO_WARNINGS
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <stdio.h>
#include <stdlib.h>
#include <stdint.h>
#include <string.h>
#include <math.h>

#define IO_BUF_CAP (512 * 1024)
#define IO_FLUSH_THRESH (IO_BUF_CAP - 4096)

typedef struct {
    FILE *fp;
    char *buf;
    size_t pos;
    int err;
} io_writer_t;

static int io_open(io_writer_t *w, const wchar_t *path) {
    w->fp = NULL;
    w->buf = NULL;
    w->pos = 0;
    w->err = 0;
    if (!path || !path[0]) return -1;
    w->buf = (char *)malloc(IO_BUF_CAP);
    if (!w->buf) return -1;
    w->fp = _wfopen(path, L"wb");
    if (!w->fp) {
        free(w->buf);
        w->buf = NULL;
        return -1;
    }
    return 0;
}

static void io_flush(io_writer_t *w) {
    if (!w->err && w->pos > 0) {
        if (fwrite(w->buf, 1, w->pos, w->fp) != w->pos) {
            w->err = 1;
        }
        w->pos = 0;
    }
}

static int io_close(io_writer_t *w) {
    int rc;
    io_flush(w);
    if (w->fp) {
        if (fclose(w->fp) != 0) w->err = 1;
        w->fp = NULL;
    }
    if (w->buf) {
        free(w->buf);
        w->buf = NULL;
    }
    rc = w->err ? -1 : 0;
    return rc;
}

static inline void io_str(io_writer_t *w, const char *s, size_t len) {
    if (w->err) return;
    if (w->pos + len >= IO_BUF_CAP) io_flush(w);
    if (len < IO_BUF_CAP) {
        memcpy(w->buf + w->pos, s, len);
        w->pos += len;
    } else if (fwrite(s, 1, len, w->fp) != len) {
        w->err = 1;
    }
}

#define IO_LIT(w, lit) io_str((w), (lit), sizeof(lit) - 1)

static inline void io_ch(io_writer_t *w, char c) {
    if (w->err) return;
    if (w->pos >= IO_BUF_CAP) io_flush(w);
    w->buf[w->pos++] = c;
}

static inline void io_int(io_writer_t *w, int32_t v) {
    int n;
    if (w->err) return;
    if (w->pos > IO_FLUSH_THRESH) io_flush(w);
    n = snprintf(w->buf + w->pos, 24, "%d", (int)v);
    if (n > 0) w->pos += (size_t)n;
}

/* Format double matching VBA Format$(v, "0.0000000000000000E+00") (digits=16)
 * or Format$(v, "0.000000000000E+00") (digits=12).
 * Normalizes -0.0 to 0.0 and ensures 2-digit exponent when |exp| < 100. */
static inline void io_sci(io_writer_t *w, double v, int digits) {
    char tmp[64];
    int n;
    if (w->err) return;
    if (!isfinite(v)) { w->err = 1; return; }
    if (v == 0.0) v = 0.0;
    n = snprintf(tmp, sizeof(tmp), digits == 16 ? "%.16E" : "%.12E", v);
    if (n <= 0 || n >= (int)sizeof(tmp)) { w->err = 1; return; }
    /* Strip leading zero from 3-digit exponent if present (e.g., E+000 -> E+00) */
    if (n >= 5 && tmp[n - 5] == 'E' && (tmp[n - 4] == '+' || tmp[n - 4] == '-') && tmp[n - 3] == '0') {
        tmp[n - 3] = tmp[n - 2];
        tmp[n - 2] = tmp[n - 1];
        n -= 1;
    }
    io_str(w, tmp, (size_t)n);
}

/* Format double matching VBA Format$(v, "0.000000000000") (fixed 12 decimals). */
static inline void io_fix12(io_writer_t *w, double v) {
    char tmp[128];
    int n;
    if (w->err) return;
    if (!isfinite(v)) { w->err = 1; return; }
    if (v == 0.0) v = 0.0;
    n = snprintf(tmp, sizeof(tmp), "%.12f", v);
    if (n <= 0 || n >= (int)sizeof(tmp)) { w->err = 1; return; }
    io_str(w, tmp, (size_t)n);
}

static inline void io_chk_num(io_writer_t *w, double v, int32_t deformMode) {
    if (deformMode) io_sci(w, v, 16);
    else io_fix12(w, v);
}

__declspec(dllexport) int32_t __stdcall sfn_io_write_node_csv(
    const wchar_t *path, int32_t nFree, const int32_t *origToInt,
    const double *xxx, const double *tDisp, const int32_t *nodeCond, int32_t maxDof) {
    io_writer_t w;
    int32_t i;
    if (nFree < 1 || !xxx || !tDisp || !nodeCond || maxDof < 2 * nFree - 1) return -1;
    if (io_open(&w, path) != 0) return -1;
    IO_LIT(&w, "node,x,y,ux,uy,condx,condy\r\n");
    for (i = 0; i < nFree && !w.err; ++i) {
        int32_t inNode = origToInt ? origToInt[i] : i;
        int32_t dof0 = 2 * inNode;
        if (dof0 < 0 || dof0 + 1 > maxDof) { w.err = 1; break; }
        io_int(&w, i + 1); io_ch(&w, ',');
        io_sci(&w, xxx[dof0], 16); io_ch(&w, ',');
        io_sci(&w, xxx[dof0 + 1], 16); io_ch(&w, ',');
        io_sci(&w, tDisp[dof0], 16); io_ch(&w, ',');
        io_sci(&w, tDisp[dof0 + 1], 16); io_ch(&w, ',');
        io_int(&w, nodeCond[dof0]); io_ch(&w, ',');
        io_int(&w, nodeCond[dof0 + 1]);
        io_str(&w, "\r\n", 2);
    }
    return io_close(&w);
}

__declspec(dllexport) int32_t __stdcall sfn_io_write_gauss_csv(
    const wchar_t *path, int32_t nElem, const void *elemBase, int64_t stride,
    int64_t offStmat, int64_t offPlStr, int64_t offPlMult, int64_t offYieldF, int64_t offYielded,
    int32_t deformMode) {
    io_writer_t w;
    const char *base = (const char *)elemBase;
    int32_t k, im;
    if (nElem < 1 || !base || stride < 1024) return -1;
    if (io_open(&w, path) != 0) return -1;
    IO_LIT(&w, "elem,gp,sx,sy,txy,sz,ex_pl,ey_pl,gxy_pl,ez_pl,mult,f,yielded\r\n");
    for (k = 0; k < nElem && !w.err; ++k) {
        const char *e = base + stride * (int64_t)k;
        const double *st = (const double *)(e + offStmat);
        const double *pl = (const double *)(e + offPlStr);
        const double *pm = (const double *)(e + offPlMult);
        const double *yf = (const double *)(e + offYieldF);
        const int16_t *yld = (const int16_t *)(e + offYielded);
        for (im = 0; im < 4 && !w.err; ++im) {
            io_int(&w, k + 1); io_ch(&w, ',');
            io_int(&w, im); io_ch(&w, ',');
            io_chk_num(&w, st[0 + 17 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, st[1 + 17 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, st[2 + 17 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, st[16 + 17 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, pl[0 + 4 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, pl[1 + 4 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, pl[2 + 4 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, pl[3 + 4 * im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, pm[im], deformMode); io_ch(&w, ',');
            io_chk_num(&w, yf[im], deformMode); io_ch(&w, ',');
            io_ch(&w, yld[im] ? '1' : '0');
            io_str(&w, "\r\n", 2);
        }
    }
    return io_close(&w);
}

__declspec(dllexport) int32_t __stdcall sfn_io_write_dof_csv(
    const wchar_t *path, int32_t nFree, const int32_t *origToInt,
    const double *lockedSw, const double *lockedAp, const double *boundDisp,
    const int32_t *nodeCond, int32_t maxDof, int32_t deformMode) {
    io_writer_t w;
    int32_t i, ldof;
    if (nFree < 1 || !lockedSw || !lockedAp || !boundDisp || !nodeCond || maxDof < 2 * nFree - 1) return -1;
    if (io_open(&w, path) != 0) return -1;
    IO_LIT(&w, "dof,locked_sw,locked_ap,bound_disp,cond\r\n");
    for (i = 0; i < nFree && !w.err; ++i) {
        int32_t inNode = origToInt ? origToInt[i] : i;
        for (ldof = 0; ldof < 2 && !w.err; ++ldof) {
            int32_t origDof = 2 * i + ldof;
            int32_t intDof = 2 * inNode + ldof;
            if (intDof < 0 || intDof > maxDof) { w.err = 1; break; }
            io_int(&w, origDof); io_ch(&w, ',');
            io_chk_num(&w, lockedSw[intDof], deformMode); io_ch(&w, ',');
            io_chk_num(&w, lockedAp[intDof], deformMode); io_ch(&w, ',');
            io_chk_num(&w, boundDisp[intDof], deformMode); io_ch(&w, ',');
            io_int(&w, nodeCond[intDof]);
            io_str(&w, "\r\n", 2);
        }
    }
    return io_close(&w);
}

__declspec(dllexport) int32_t __stdcall sfn_io_write_plastic_csv(
    const wchar_t *path, int32_t nElem, const double *mTotal, const double *mMult,
    int32_t isComplete, int32_t steps, int32_t deformMode) {
    io_writer_t w;
    const char *cov = isComplete ? ",FROM_ZERO_STATE," : ",PARTIAL_FROM_RESUME,";
    size_t covLen = strlen(cov);
    int32_t e, gp;
    int digits = deformMode ? 16 : 12;
    if (nElem < 1 || !mTotal || !mMult) return -1;
    if (io_open(&w, path) != 0) return -1;
    IO_LIT(&w, "elem,gp,ex_pl_cumulative,ey_pl_cumulative,gxy_pl_cumulative,ez_pl_cumulative,mult_cumulative,coverage,successful_increments\r\n");
    for (e = 0; e < nElem && !w.err; ++e) {
        for (gp = 0; gp < 4 && !w.err; ++gp) {
            const double *tp = mTotal + ((int64_t)e * 4 + gp) * 4;
            io_int(&w, e + 1); io_ch(&w, ',');
            io_int(&w, gp); io_ch(&w, ',');
            io_sci(&w, tp[0], digits); io_ch(&w, ',');
            io_sci(&w, tp[1], digits); io_ch(&w, ',');
            io_sci(&w, tp[2], digits); io_ch(&w, ',');
            io_sci(&w, tp[3], digits); io_ch(&w, ',');
            io_sci(&w, mMult[(int64_t)e * 4 + gp], digits);
            io_str(&w, cov, covLen);
            io_int(&w, steps);
            io_str(&w, "\r\n", 2);
        }
    }
    return io_close(&w);
}
