import React, { useState, useEffect, useMemo, useRef } from "react";
import {
  LayoutDashboard, FileText, CalendarClock, BadgeCheck, ListChecks,
  UserRound, BarChart3, Settings, Bell, ChevronDown, Search, Plus,
  Paperclip, X, Check, AlertTriangle, Clock, Download, LogOut,
  Users, ChevronRight, CalendarDays, List, Filter, Eye, EyeOff,
  Upload, Inbox, FileUp, Cloud, CloudOff, RefreshCw
} from "lucide-react";
import {
  BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, CartesianGrid, Cell
} from "recharts";
import Papa from "papaparse";
import * as XLSX from "xlsx";

const PORTHEALTH_LOGO = "data:image/webp;base64,UklGRkY6AABXRUJQVlA4IDo6AAAQFAGdASpYAlgCPikUiUMhoSERiiSMGAKEtLd979Ju0R+9hQ/v3kbaWCXmf127dOYfOH8P/H+nByD3Fb7eb3p3679Bvozzq/6f1LfqX9kfgF/tn9u9bXob/wXoB/dj1kv+H6wP8/6jH+N6kv/D+pN/FPSX9Xr+59IB///b16dftR/W/yA8zH8R/c/75+yPie+v/tX49/2H/3dabr3zN/kP2z/C/3f9ov73+3fz//nPyu9Pfjh/Lfld/gP2l+wj8R/kX9x/tH7Lfk9zFuw+YL6xfNv8v/dv7//0P7R6jH9h/bf2792/st/kvy3+gD+cf13/Ef3D9xv8Z//+iZ/C/8L/k/6P4Av5d/SP9d/cf3Y/zP0wfyH/I/xH+X/9f+/9t35j/ff+h/jP9V/7voH/kP9H/0v9w/zn/b/yX///+f3mf//3SfuB7IH7Mf/gVyUEevq0cY8hJRAOghbhufUAdBC3Dc+n7JdaZloMF2gDf8hJcJC61rhHyElwkoV3OGZA+5JUAuZj+2swaIV/cI9y4V4GwDa2swaIKq5W427QA9xv+Svg8ErtAHPEq14/zhbQaLjVJ+NfDudseDa2njVjVLNSDVKIQLqzFdmtuBwf5viZw7kn0UnLjqaRvombvgpJWmR78Sv/uQFcK+carW1WxqhxjOMk3mHj1J3MHB3mRtvC4boMCklWvGq7wwWgG25ItPizEpH5qLx7naoNDdGxJ8Y2T5C/V2zMYCklWvGq7yTJNouEe4YFJ9GzPRZDMOkpmLUbuWrkEcsyRjZATx/UmVa+NVrMeDagCuCiVrLjrcRS+k0nGmSpJzmjJ2BSEAAEPVRW1ZRuQBSffEH4/YNCme8MFlHu9Vq/K9MmgWT/SjIAoSvdNdcCB9d/3I9T2UFazGqNeNV3knpZXeGBSSrVpUndHi1tz3fV84wzTeS6XILXQyprRY7XQvUhSSrXytjVeJXvjBIsarvDAoxXChbNPNLx07ARdd9otSAYiECzqu8NFjXVlKIQFJKKkPDqxCSL2zuJBYUs7ra39hUnIToGBCYzdd5Tr5tefzQygDqE8ImcvxB141Y7ner87XiCMyLhztgkr0uVZj5P07Mf7hEC6hVcLzzNwk56SzEM9wbWuYD4C1qu8MClA+Q673JKfug8pGzGSJuABtDa6IH13SpGt+3RrB08MKI7qfbOR0BjWE11E+5IkNdg9LO/eteP8SVa+NUk0GFp4xvrYoyhsVJvQs8aCjQu9lIP7sxRi6+zOEAlDvls+p84L3XXJQw7zQ0ugPeIJVFKcNFjXVlKIQFJKteNdHUeVqCf4asIYLGYdHl6WNLBAWTPd+HDSJ9t00G76RFuuFceNtnEdkv7bkS26sxKSVa+UrTbbpJF41XeC2EsuTichRv0MJWMXZDw/E/Tf/FS4dtEUky/ykQEkok2tqyjXjVjwbUAUn3vAsP9Yb0mP6scv4wJtiF1on3KDf9YmwLW64V1cLtKGE+8xrn0FsrGRmG1VLFnHldU5ij80o1gvYv41hNJu+yXXkCF1iUn3vDApJVucIC/NdQOzMji4eWjnP9K9MEf+Opm6Vs5OowH5kXo/4AiolyeaxtdEuPvDRY1XeVL5Rrxqu8NFzVJfsmwp+71/aOzvsM/oecWYt5dSxmGE33vDRY1Y8ErIAIZs5VrJq29Pz2THb1RgBLggKJluzbr1n7MdCbc+uAW+yOZ2xxfXDAWHqq4d2+RuZnuwN9Ev9j8Oj2Ukq3IAlI/zMeGas+5vcnJ6maAa1Auf3pJZC5nBjPqSSJkr5H8sa2jyOgqBMOeJTtGSBuLCrzi8oQEL0GXNw6d/xNeKlM17wE1fbycv1YH6uAfwZFq+iOPqXwzurEpH3TDUsm8VOwS/kqCneT0o3O8IK74WCh05WbmXCqW6Wfj0bPg+N1u328uGq/5atw1+SvpJZGGx4tdV0p5quvtuGVgmjYA2wFKMTH46XgOFvO3KpkrrcKkHRFPLa+6ojh23XnAiaHxfss8QrGt774e22wi8VemRdH9b3n6tIjZYIgJ4tGr/aSrw0TQAL79ENT6J9o+Ocu1UDRbHIVKkAnVncsKjOuhnvKTIeZq+bZAY1e3L4sB7TdK3cUqFEsSYEDnCzaRsO4GtpaGVQNqw+WtHskIZouRgSnFECmOeuWz2y6X26D3EPjwx9XJdebtRteVgw9Fq+70SJxiaT2CJC+H4tjoHAvmpCvLO5yvcgkaOS1sZJBKxX4Uxog6rg+etyl0TEwF5ma/HB5qECTEDEjzB+m7pI8XrcYak1qXKubwom+A8r7v3AZeAj1JDcMuwn/wQG76j1XbmBNZWE1yaI0H8aBRyv2IeF/QEAKKWMA8WseNeJHPBDof/16zlew6ikBnr9tcaRZdhsGsivjVcFADSk5SWcut24MNqWcBgYiYkPe1+LwtdTccvIkM3LNONtwGLqxi/a3DnsnJjfReaP+JAZhumnvFktO2nSewFUC3s2DKa5ebw8/V4wZdks0+VaRBSRIZMxJv+QdmqYd9GZv/vvb+1/vkg+9AYDyV+3p7A1nI2m036D3sh9SB98SogSSTLZ22QsF2SyHy6r6ANjCGGwMV5st/WT9WJ8E9aGEaagqUyJRmV+hUvRoeX6iHkwYuXZr8lChru0fwEtnUdo2ABnMSfiTL1JpPfPo2e+L99d7e+8Zk+4rk7skB/9iQk5ma2fwVCyNVDbLo28t29xnpOMhjX4IEFpfX04cEZjkpQNZSn94Dl4SzFrxqvEr/V/eFISLIEmTVY4FoEE9l3hgUkrRCArhXzjVJ+GqNfGqSaDAAUkq141XeGBSSrXkCTJiUkq141XeGCzqxqjXjVd4YFa29yApJVrxqu8NKgFlM94YFJKteP8T73hgUkq141XeRjxqu8NFjVd4YLOu8h1XeGBSSrXjVd4YFJKtfGqT8NZYTSrXjVeJXvvDRcrcsoSadm5AFIwAA/v7arn70nZC9Id3bPll57baQeUVmUEn7mXlrP28zfqMeA3ADiPmvIL5qgmAkXDuikfSxyjpwycy6xrABH1W3Tfby9pQ1yEHEbrAt2TzcTXuF0GigsOlod2kj8t0epA5mo+3R/srdLqeZKsqDRnXUWRl0qpXdMhiZBWdTVVWgpPkCPighzWspGV6ff+tVnVYoGlcmG0yHUe5ToO1L5EaP5R1RdaOIQaDazORmW1dm7cP/2PmJTOevT9Khiyq0ZXolEUZBiPGYOGwZIdJMDJ8Gvg88MEt/Jqe/qdDxTxHy2guAxHPivUDdzy1EdcbyIf7MAhXjagGgIQImmQirA9hB4+jKflXRs6OI0FPpdVQREZOweI0XZHVJJR2E27DR71PrY4OiEywgf7RhhSVkxSLaf9DAackQk+cddfVK0mO+l5kmIUwwT7MeworF3OvTXU3IrO63F7nvS3XSrxOMK0+7TlY2ETpwnwoGOOm5w8iwXgSsNRN9UJb0K4XZ/zksA3zaO8D8mXuYcagYt+ZQCKx3E5NdKZTZkqHt9ZSPyIG0Wz+u/4HX6lssZ8j7zYoL6C59gr6ciC2UCLULCjR+ilQyTqDw9fWtg71gEm0OV9Xl70F5QpM8tPsuzw/6gvUbI4RmE5ZaqHc20iH2mbPlklQc5w5TAE7w/g/kvHsbK8IoF3u8wSxVIYbsc/OwhIDE567ppncsKr5mcwN+oHY3aA40TjJ/1DBKlnZh6PCjdwiwo8VhqiyIjk/1hV+IOQhxVIn+gAqOTiQ/s5zOABN5CDGtw2y31dB/KTfElmyYdtFtVdyKs+0U63F9RbCRwJafPRwUNc8K/DwL7+0KIZQtMUhMyJmcUvmWs6wS6ipkyqyl1jipo80LsUKryAzjW8K4Llj4+76fVnEL5lLIgsLegLHJw4z5dbWIfFNOx1FnSS++FyXYzS8P6hhfZuyGwmPCUDgUdZ/ExHTG0JDuclfwH4eGUZpr10q/5eUecUZt/uW7f0FmzfQPgMSwkeqn5szR7qPjokxIMOSU/U1GJcUFklI3o02urVAmNcKMzp4ZAhiHeIhq8w2l3aBc3F15u9ez3tI/jHrQago5BDprwOvQB5z/7WaJu7lIzIa4SKLmS3pF6b6tmL73ZHFJ/yhTpi1akbGfre8g3JPfgFLJE5LlTm9yW6h/blEo9CREAfv/JLsx89wcP4/+fG7zOxLCtrWoqWfUb9N1NMzDfnscj/U8wtqFN6b9DUts04333BtYxk/5+QMcXaAC4cRqDqMLNtHuBP2+7QRXg8WgYG13qNa0MwGfl5/lQVGJu3ZQWFymPBpo7ZDRwErZ5gCarkDfao0NeVSNZYwSAOUe8P9r9drfqEY3xblTWrhuAmJt8s1f3B+dQAd/P5wMF04CEajdw2C4JrYFGVnpDElO5X2DgNR+Sav+DA9kumyFBU2d6SEUOzSFEv2CIoE3jXD2wyW9TpvuyqK81Kd4r1oHBtI+UqHwkMNVzbcQYCrfZ84dH+VcbTNYoJjrCTEVgP1dLVF0W/xh8yUp/a5p5LFJ75bRC8KimJkhzWi0gOvx2DziVQ273SKHDu7ffSPtMX6NSYvIK5u0OHxk+9xIkCfn9g0XoIJSnq/gfzPhiH5esEFlHlsVle9N8JJV/VncKYHP8t0wQU8+hTIUXrjQC8QqVLFA6pu70U3xLL49Gp/ZiJfn1ZNmkHO/WCfGnq3JhdYRilzI22YUahaPAkRhM6HMyEJR/CevcU53KhkE0OhP2mkvbHyw1UAzkbGCAcdkv8QMRsjU8n+gFJKUzUN8A97I7Sp968OeZBgq5FMLICr2ska8W1udyCnNYNK7Se0RCzdF2al+Hi5XoXR9jnpl14aur7IC3lTOvvpF8mvVBLd5wDDZI9iFh2JEibWxs+Cc7T3ZE03J+b34dpM4IAAAR5H/gpaqE3eS8olt+MrC9QHkBLElAe0neTZwltg5Y8tjKdJrC3VQ8f4Mco0ScrBh9D80Jb9aFR6GSByaiT0tzrGDown8jc4IL9uOAYsw5LvPhQSya6Wbuw758L3CiQNYH7nlflDiM8RuRYJomFyHXRCE0Iw1Ri8LznDmD3/vZ8DsYocp5V0B8s87mRrtk06ff+HfC+AHOFyRx2NHXtxHfetBqEsohFvkpeX/7IyjAOO5/8zV3YMt7sdkZvZedRvCnddMD8v7xpqkRyC7gvpyzu+3wMouUPhpBKuZ370ExF5ymhgOLM1X2oJbNcR5ClHIKJ0NwOMlcc9ZJUlVoC6fVSH48zWCGk38n6ej4x/Xy0xPKPdaqAVy5VsrSqCRaEQpGT3+TOFLTFq/K2Nq5vKVoriN3HJHJdZH026y7//wPWRd2t2KWtJTlqBPsx7pdAozBmj7jwZTvfNyGuUGO9yv7UVPO5lSq2xUvwF0PHmU6MTa2CMPS4BAK0CBJyCTBR6uyy4fpEMuZF7IGGpUsVQB21G5nVbJzg6sutWXEA4ICsaO3KxUCT4XY8p1i27PGPijh9LwC+LLZYM/tlF8WBM8YF/FvE0JsOWO36cJoek7oWamHCQmnF4NY+LcrXf1e1qZbnAmuxLHQbsPYXvknPIrW9ohgtykqfAcGSqazpIkePQAUr2Dmzj8D3OvnI3gvXq2eN37Tkjrp+B/JbPv4PDJPn9Yw9dBfnTFPu000kb8Nws5vPixRAKmQrXqoFDBlaThkdd+DAShE9146LiCc0UKoGRaMxUghuP1dtqdQLTfrf7kxoqvcJrfdGJencw3ww2EIxHwP36K1+BhgM0/OrIE6J2A8X2b3DnxrEjJu+dj0NcihAdjiox0W5chcV02gx6TAkZj248zIpMdA2Pi7kafUxFZh/9YwmEByrPSnuW3B3lw5w2aB21LisW/srbzgr6Fh90Iu+mhwkxwQLn+YrnD4LSjE70To/Elg6hnvGgNIEHYDOhFS+NFgw/oAPVx9hDFJ9PkwXeRyUJ//NYUadYFSJUMGkjSnU5qAmLkKecT+Pqq5hxxrX2M3+4NBPEZz/1+eoMK4pHH/7joWAdQuygSmmJPLZiYLXNq4rfgyikKY5QVcVzYCflNHF/iyCTN84Xn8mFIRPelanQH9T+D506gnoHf4OU7CBOY/ejMtc0yFTK0Af6PV3k3B1LIiiB5BF2QcuFdbCAzqEwTpIVB030fs++Y9Lf+YT+PJPhx2d/Kc6z0yNM14yMRAesAANdP2e4yPJePgbrJ81/nrjAcYsmoF31WteH9HEWcj95P20Dk++ayQ8+X+zF4RpuR947z0xXhUKbwTNltXHlcZgjl14m3Aeyb+ealdW4JHD+UEKyzDDA/5DFldenzz/iMzQjEuXMsXJkYFN2u3+g1HhFjdzt2gpYvWdLfDkIyBO44I7vAiHhI/0G1pxSWB77U8MwM273itgcsj20SJmZyNEjHncTRrx4AACc12Wh0uXToynT3Q2tYoCFqw3ukv9dPcyWQ05kZ/P/oNQ0XBu2jQNovQ9+BGz2XExgMwMa5NU6OcXOnbagQPROd/t85CQVTBTPDiTJPi6MiDnSO2RKTaYDlkJ05dDmXyZY0F3w5IBvnENBWNDmVOdgbh3iohgcOiER1NdiEwU+GUV9VaSa8fZEcP2EbBLjTFMEqQjg4poslq/EbTMm+FWfmTlsIHJC/WpAHn97d/ZxXG13alPn7R1vwa2NmcvfS8Kq58gNNWvTb2XXIv7AYSk3ASG2AiElbu1RvSh/d5CxKbcUeVIMjTw39G39iU21+e6XrV4uVzYkzevWnDOIMg/KtOnCuQRB6IdnXVvU6dZw+DTzDRXBF3cGxMwY57ZJ9rL9J8vjsA1dN5HiJM5Q00dreTIK8184yEVeo+X7yx84SKGa8X933qka5Kln6N/4mYoLPrF84yTxGUDaPFxYsCPBBiiYLks6xTXTMmunryIDJBY1YaWXt8T2xgRSFJq49rbq+3KBw/j+Z5OLR8SkUARqRfRhtBto1Ew/k3Q4HNEfzP9QqGGfF9hsc8Qnne5015gCSHQcg4CTMzyXH3rAABoAUNtQEtDovid76v+KUViVr6xCdFQJSOfeGaTEDzOHCONOpN1DTohJYRvbXR4ZkSMa2tNFWTWf/S5N+5TNu6f4Fm0LMdz9pSmIwUoHVoTs+lYErLcL+7Cg2C7BZsQC8K3cNoVdTuQzehOiypiR1IL6U/lh/Pd4nkwoMZCaIl1Mrc04eVt54N7PfbjZbkYsDqG9ooK25EnrY2FWdIt0nn1oiTA5ZgPOhLsqvf1yaV1Jiy9WdybNwjJeaTE6ANLpBdRasiir0kefCzls7YMxdfXLfSoia0nVSxW4X4JW/HKqCyir1rZy+cQaDSneXahWVs5AB9BIBJ2BzfTySjamm7bIDHopECYMC4c4BWKMkuRg101C93NNgc0vIpc55zsSoRNRxpeqv8dw48LPg8KmdomwdNifxd+0yHBHcu11q2jWjDGrnVScTErbuEiTSqXExfMY11WDGgb/9s9CUcCx1m3vAkA08N/gWxK2ad66fhNuebBvBeyJMEXca07Enw4w+XPP1lHwMfEQURj8GylcL5jLQJRYXDahhf3x/nbDt2v//rf3wz0VH2deDvHqrawFIzmdpBi8y41vjVTg79Ti4CEA4bYX7i43KGSp5BNVs6E52TOXYhFNHy99GiaXpdihXTGpqz9WfKBJJZe4Yvotb+OGnX4GfsCkpYJJq7RoQVmBYW35BfiHJM8X8Zwk3mOdU3c8yP4AVcl6nbjowM3+2CbhoUipCN6tq7/RYF85QmPDGN3XhBb8dk1rBZbElDCn7WKk07wrcAQS7Cm3WveXRLS5kJ7ii2cvRMMjwG7fjLGQBxolnedBsPmGB93P7ktAsYHFxVKd9NxARhP5pJHpXqIfb2GAXxh3ohBr7MNAozMB4BPeuTYbFQCLPvRs6QJEKBs4icnlhbhQA54Q69OQUi6Ifu1l89JtWcmJQisQI+fibAJvH9+puJD5NL3QTA2cXL3uCNfXdqGCORFGTMDwyih9GRLUdBG+VCH70k6CyCMKCIkSpXTCzEFMi0sJbhdCJQ3HSQ3OvRnEUKy71GVlD8xc6RYHqMpi3qTdMblprp/sXcXVYmT4Bd/wS5xbd/IJ4BGAxAtd1V9RjbHrnz23Rvyykvmf8eV6r1O19HSAltWo3PM10nEc9T7VmbzVmzle7889m+fcJ7SxEhT0rmYWSaf9SbgTQ2pE3t9MIrGGcH4K6GX+FFpclUSc83Rjzhj/t17uIltlbh0bhfeX2vcq8hvW8KyoUhQdXzLLYq2Lwl027RSTVIx/8kjie7S2wgIMClRW8UeWedSe2S6ghfLNZpzovFhsLvCDsqEguypMq2525L6GlraETMKYowc0dASalBTjemaa/llw3Ex6rNpdrc7mOo7MUMS4IRFj1zN7Xrm++R2uXuF8ePymPF3E6Ic8MlFcaaiIhKLxajM3lkUOBGcQMAWQcM8rIUjVB/SZ9egVe+t3CKuDBGDQZ1b31xGJxI30f4qbhVpPl8qWkCAowfpIMHFR5ilsHnxobVc7Vz7f3Pr+9JPj64pzey39AYNwO2q//U8iigQqFwa3XEdex1y66y0wLj0pe9SRmCGbM9NS5RiDNc3z5AoszC74//M4dR9AZf/Q4vmNEVJDm9bPoXKUYEMmHBi2M9q5Fh7H7sAy6poi4N0fVgkpiy5D0xjUZB6KqwxdGt2mC31TFWL+TuozaEMcUM3uN7m5ZxwK3ApyybQ39D1HXtZwOCMIO2erUb105OEZwY0gZ2DX+jRwOSRwaX+m/x2S1r2vuiCa0QyclyextBxkGEvQqp1sr1bxZuw7AMTxW0DDhIYYYrka0sOizQoM1RXYKN5+PqvYMPeCepg4nsvYnf56CMzvy9SMw9G+m384mW465thiGNURgrt9NssMimcBlft/o7W8GIZOrV2RLN9uzXyiIBzaZ3jQSt9OJj0wasVAnqaRlLUKlUOwPGAELRmR/oG6paiTn3stXIRqAV0Nb2j5PhA/pPF1Hu9aXsbzgaAAK33asAyikp6IBEh+kVBlmd2YADlOZei49mQmABGDdgPmhvva0SR5KCqE6EPvoPXx6KZyB3nqpg8YfrtbBx1H97X4QGRxQj5GMfL/dXBcX8DdjiM1ThGgnugR+an+bLLtaIBSMKfaWSTfV5REMqhZuFQhJlisX4P2Bucz7k3goA3FKU95wNScYJyaepo2F5aSL+HZ5AIS+P1hZsGyvLsxL1lVxsT18QxHB69r+32hjOjGKKY6QnIDgwyy/sxqsrmyLOX1t16Pv7XAz2Suj8MKlkz71CeaNoRR3yUbEkXYaNll4pY+L/vSMcV4GrqxguIfPoW677sR/ivIkeqD5dmEiXlQRCjHZWCZ2mvRrc6js9lm5NLCBxR4MzO7SFqS6RHNJN4jlekpJhj4rClclegSsYAVZHGVbBEl/ajlyANKkCwY1RHdCGEu7Hw1RWpv8AalJQmtZtGtxmfTYryLQs5G2ctxgDnK2eIYhHpnCiqpkOocEAyDx7QgYIheLskCzKxViqvLXfEI+3oCimQ2Dbntz/cEvNEXYo1TkGep13uFeK3MmG/AwUuzKRFu45Cs8O/pQ00uIv6f/dtpzt1pWULD4WwrZpp7Pz3quVIeAAADMB6wYTeYau13uX9AXf9D+P83NF35CIzeIuiOjhzm9KTVsFI2wn0t+HNDSAuS1LxhVRRXFr2FGw6+QuEw9IM1Oq1VP/3GL0r5ltpCgWEUKX3BQEzEaMF43oIopsvBNi8qYk+nMnDoI1oFzk8ZgDj7aigODCbNHCRpOiAvClgnvDRlsB6GVBROvdpUQXJd1u/JgPbJ1+vyh8Ifyt1lNWiSlnWrZzAO/A+9zi0AXfzp7rvHAsDPs4HU3/qfkJYAAABIWXfjVDTRgtrQT+pXjuTEXIPZZav03uG7g/Kee/Brt656dJIM6sgiisBD1JP6LhakkvmCs2AEuIZn5FnO6ZkxS/ynoL1gGCRo5UypfuaNnLuFLEghU0xZ5f0D4/3bnyhDIxTJQMjFWEjzAugLmbPJAkP/0ZNIUb4/w43Hu9nxlfA3u36y5NKlXwd1rWBlX3WlJO1bQEMKQFAJ6dVORxciQmw8ivQI/OPsxQvBbELLwI5v+6ms1g5xJDcVoP+BbkGH/2W/d9SgLJtskaM7DnhmXY7aeKsE6hQh6m1fEy0HHZJ3DDJ2BsGMH30s/g9yMgJc80cTsG9p/6Ud8gbOIukHeE3RJBMTtN7zsNJ3HI50JuZnIL+KU6bcRbqGUgGv+YPRF9MCfnygc+uxJPplJRxiOOPgp6iteurL7/X5d7mNwm7P7zDPpIc7GkFzScLL23LwlCVepsIUv0xmbMnUzQomzV9fEoAQMzok5pfmkoIbxXQKEViK8oa4OnI68vMBiVT1Ug9jxP7KeLI77a/KXyhKvUyrbZp5A9mGQ02nJ28qs+epzunJaGJdpOM+fgBNu1kbXRj27CAs769VtqHdOvSGjeJIRrU2Z77hxD5Jc7Ws/BE5+PqEsl4ODRidn9u3/PD7HzcKoc2Mcs/z5fjwUBh0uJocHUaW3iop2R8HBCn6Fmdaczgg4/GeQDeOvRUvGlvucQ7FPE8IpeEA8lNFd+xriODyLqYDU4+A1XvBt+i5EYkIhehj7XznE1sfFCYWE6FOOxj9mIzBt45hi9Fr6Jazqqe2aBacDvcHU16hXjv3yhygdIEJaCschnIq4xCdA8pQnqNNZljhwiHUz2Wzo+jeESd+Uad1boXEDVN1SKSileJbrrPbplQZ32GLxInHFMCrepC4nmwrPuyd9B46TXcKkyySsCsBRk1ha20rvOjCx+voVg4bqJr6MvOsbHG2v+/pOfpLeDM3lemUyG/gCcqzFKPfmW8h+/hxNrZu6lX6flZvlFBwh3/guCJaZVzqOhe5QQIBas6iSkwyiNM7vFEE510/Ulgn1ubER8vS5DC2926Y2wTerDJ3IywTOujtqI9MxbL7xB9KxBvz0qZS4QFa0SF71fScmgR7oj8oxun9MRd8HVE0xMmhytZFkcUa37ugOS5c0yHpPYJ7gg+WZCXH+9Fmjxqky23rRtSji0X1IP+PH8CEtO1JlbkSerLYnuBtPElWp16Vr+zaUpjx7bmuK3/6M6Xl4S+2hbeK7ta/Yfm6Z40Ed/6v4ddMRNeq1RCy9MeAOuYvxATG17iGybOmJJeADkfSDbV1W2LVJqwQ8NBPV6ZZbuIWHUrb6FMDfcV0ZKrpZxQxxAqcpWDapxz4OdREi5MbXzsxxPMsoGuFI2xh2nd+dmxGUrlhlHrPKUjGEFsfhsoXDn0825yT7kyuEQ9MR6QxJMIAXQhuFqznKKk51rzZ0Ny6bYTF9aAV4btZn8mO/ybmIyT35rmqGGs6WryhCxQIUAM46MKXvB6S85ZIRhLHZGkAUyRyOTZd3raGiRRZUDWLpVc9i/+fVRAEUKIr1WWhuOXGbpyPdbDx954UGriaGrzEgqhgEsPrK6j08FnCi3KKdcG7D+Q6lWzzqQ3GrBqj2V/2wEsJyqxaLiYscw7OK3DlYe5ZEUS/MzpJ4JpXvgHs8PkGprriFdF1S6ppW081H/xygslVAWOSw5U9Rwff9w6jfzqbMXoQe2iwCg8yuLbq/OP+QdjOwB8q/gtFhGO0Yn79de4j1hHWiz/DIEoPpdEAFYnLvZqbj8R7cyjFNuTwm4prJvbNq09Wv9lLG2n6s01szoPcEezxSvcjSDhrXaSaYilBmeP97Ji7HfEDqMSOv5KCZCWI5WHo5fSZ+uUcp9IcNh7FCdtbO483MjnvH24d/xmXaqr5kUwEHeiB/jVVC3+Z71FRXY6eAG8hX19oNHWRfR9hnYLO5owm5Uv2OBIw7AWT1Om34CxVMXIcde0L+nU3kbRTV2ocK/wHsGbYDN6Cy6HRY5YdC/R9FiCR3iqYkvFXWUQZEuiAHoLFOeVLpUUPP//gBVKGzvlHqyvf5GEGbz41UAC3/ZrUa7ot/OWngCbVN4Elb2ZywJmUWm9GnyI2L4XS1ozCQDR2OGyKTjxgrmdswJMXbhcEXcWyL2WBenpb8wB0TIQi/hqp82LpVnt3HPoyUlx9Rx0Uc5oeAsegTVMiGISYTf1459Fp4oSyVNBuLDDFI4w0uqBrz5xkIPn58VbwGDCtIXWJehEzS+XSSxgRP8Xmnc7e9e8scPTUAYu68/x0j//YkOaI3qz3rpqk2DSx1z9Kc87E7/pNEXBdyiXdmn5owyChf8s+LmHE/Ngka6sykvWGuMQfdeYDony7dC3B1azjxGWulpPyFiHHJTwh9bqjAum93V9S8P/5g7fzTiPOyXSGauajhYp1IeBt2kHGtgmvMHLkN7PVOzxkDsg3RMRXkxHDZ3FH00UxZTRssxD66xUKklJYAfvkFyZeKASx8PRKSxqP8oNNe0GpAz0G7dFR/zz8Ihg1p/baD6hf95he9mcNv0wZWb7TFODIv9TnEo0IDLFNUbefpQvsum9N7h1BTJs7cAPJTMtlMilHF9yEEwLzDTO09HrgRv3YyvUdoM7qTWm6ZCyimY2evuBK/gL7dHwctlXVPT4U5R/Z6MjFJ6AM4uz9F07q9tQpRCf3+iAZUVuHSOmkLATMRxsh0MnF8JsGlBXf8cO1/ga2LX1/oQ7HajKE5hRbQqABmB1ePmPSAxeQMEpOaCR6eviXtDhVoqW2GRit42bG94kFdXi3iBV9rouaW0ri8gWrF0ZCi6fECvwQN3e1pkeyyO3FKPLCKg9UoJsG3ZgJrHedtwik3xUIUmsXPU3uCdxIK2cWDEqACowJn8FoJTXZUtcLH4P7movj1FcEYN2QKIT2FGkDzAhM0dBEIAZ+e7TaEWxOwOQXIVp8vbbEG0/fOaFKxXPJGVAFQrGUK1VLunJFu7yd/6XI8ErDKSDTigsJikiQC1oxisrG1Qu7R3gOZ2eThS4r5yxmLhVUrnWtEIVro7/bXgzHtLqU5sCqm79vpRGPJIAE2+nZ2msuWo9RaFKkgLJFXx3FgKr4+ZVC4VNvqzfokAkPRs7JCu1bgkL0a29bvKx1tq+bjzJ5Mk8zZoOpvVvS08s5GJF+gDBYgQj5HMLY9yp8JLGhlYbKxAPNlR3PFfEUeTVckEbpgWL/8KJaM9xxVv3tixiRKryww7xZ/IBJx1Z4VLFmB8c8EYhjQoSQ2O6nj6a5cMmbuFt0cw+ebq+U45xg+Vv5ReZr0BpcXOyr8a4qoQ9d1Lt7uLInGNdLSTr8UPu6VCYLHNBOba4d5jbk8icxy/ui+F9MZ5s3oOFywCiLe3g//Ww76rGnOxGr12JUSji7A6yjHAwjRBjkKU0b30Mz8AXaCia29fyqGrNPx/q8Yi0ZaDXtdU5X6ano1DQ28j5s2BpK93negHsbqesGAijLc1eC4sjlIqGFUNPNx5HdgXKOH49/xtHZ9gdpbd4G4D92JYdJU7nq7rXneFFQWu4BhGvpub8TC9Whtj4KREmO+ms3ZyOqGkcMfhAUJtNW+RTPph4mtdsO/z1UBzYiLkeEjw5gmPK8f6viYD0Ak8HYlhs+8QYnvNItWZNN7w1Gxha+8GnD/rS2I4eRXfzc4EJlgKi+CQd6DRfXB5HsgnRWkqn4S/kCqZqadIotJ81593sT9sAmi9emh6TjYigaWsIUijy10PZ4J8dlsLZCTKP6PaMN1t3ktxeUd/1M5tricNoE4/hdQ5yrMLgc+PLR9iThWfMIq64laIV1zhvyYakL5eL9mRnZER1AjNm+AqdotqIYvX0fcXsq4YO+GQEAhhUAWSKwM/r8dcWSDoW/zhjFy31Tmfo2975AAiNUeJMjPECBHedAfvE/mira4SFzsjYvDjBYFQC6UO8PdwrTh05Lc00zu0o4mpzbY/YuJyVjLliBdRyjwu5YBVnCBMjBy7oT4G1a4C32l7u6JsXSIa3PUeoUmH9FJ10QI6dXIHKNvVVUzh5KFilhe/sK9epRJzsEl4L1TvxB1H5K0Oo0d/EsAKZ8KqfKZCEu/pGVvXtRA6twYLEDz7OO1gUlvyJ4ma70/37l0TaNgHyuxEXxi/uITZiokmEnWXXxVzrkmJf/mrVfKE5N+pQR7/7OEMca7VGHmW2LjnH0vubKalgxXyDbBlapLwSixbUDOrwezNvxtXtIjQAzwP1Elaso2aasVscABZ9uv/mWYeCn/GoBrycSvCE6ALlilqB9ThJHB59POBeee0nN2TFG/VI82JeIwlBclp+DFxjL0HP8UvnqY9k07Grdo2KmRgZiUpT1NX4LuI4t1X48c6r5cVuJ3RRTQ4jryulgasDhnamCnEZsKEluuYUQmt+Jjb24gTQF7SjQsa/Vj401az5NELzm4uoQIp4q3M8LteMQNhMNY9XXmn9GX2fxvJ5O9ow6GOUYXIEFAbJnWg5/n9byQas8JIc1LCPx46AKwr3FbAyZNXjzHnfARx/1xDJ0z8XPvi8AykIyJvNpgmGmXytH76skKKaSeHZd8L3KUUps26lYIkbaL2UyEfkoPn10PHKJ0HM0xLpG28R7hQ5Kh1S41zjJcCcsSXkJ9DQDqizXkUJp0EdgdOz8eePDorSXbsOZd1SvKrhskYnVvL+3nQii3J2ji+VEKHl5SpeRIG+aPKW5boWhJSFYfmNIXVXOiClqpG8Y/DZewj7HHdr9ute5gLABZvZlon3KwHlah6CIAKPLKnfJ+FLhHjK0as1/gkQfRW+AxOuWFjjSjcY9qyYAyRYGh3pATPYiew+EO3WaX6DTpv/kVNCvX22y/icutP0tqbvU2c2pe8CVEA310odZYuZUGhk3c2GD1t1A2gUssjmvnFeZoO4RPRmN5jTrUd1zZjc64MQgA49spG1Jn43a37jyFwaG5QVt3R8lEmVLFBWvrWuXI+XTCcXf7yfj8UOFWIxfNpifCTVFG1tJFeGHKZ57e5ZJv446Ps6FtboSiNR3nBh7AMR7SVPen/yCBGOId7mkt17xWWcyOYd+G93xPVtQDytkyMtMjaPXuYOlnTeZrkcw28GHirPZycV8wF2lOu8EGDSpQxfyNEHdtZHvhrQ9rei65M3HGMVgB+l9Ol0xMFDa+eN45O9P6ZrQrxxShmYG1Fk7NjAv3Bw4s9IDSSxdzLf6TWYp0XgOrGNu62b73GnieLRUAsLCoorMk4sSgXyMedPFbfDp0cFX7mdrtbDhDzgpurgMiRyBOsgCIzt9IdUAMbgrfpkOgIkIZn2whuBQ2J+4u8s26lSwXv8IiVyMFeUDIMqGN25RFlInqNGWs9p67fbPC56RbLfflplxTV554pe4R9D6ARYLe2gCOORWkax7XOjOyuVEepjWztNCcJ1LYucqYpTHJjDZSNZcOmTivcAnEbEZAVbhOjw+fGCzhwBvw2cbXqc/anNChf4KuknnvwFOtAzC7nH0iKIVyVluPMyiwaFdurrVUHiWMwkgxZ/tkqypXYofPbYMzx2onFk1PG3fS+LH46XHajogwMM1a9vOLVZC0PEWWJ30rC+rAJMV7Uk1cX65UQcuE+GOwrfdwLpE+E2ViRpCRmZvi9XulTIvRRsHcLMwmUGzEpWPOV9dP29hV/DntwKIbHs7fhbNNpRAxH3fDWjh6GRELE8mBmcO9bGWojXJ5RfnFPqdlRZRIjYv1tFFW8OKBsss0Xx4wwkHfx1PR6PeIeSFlkAvLj0iVzR1+mGgMhf4hvwiCNE252hnbMblOgY7inciZFLfbHbhBHTB9m2FrS/ZF2y9K+BrNLQvL5CWQVE2qHnZUlqCGwVuK0/ApSXJW7gOO5LP4lJ0a9k0LbMiATg7i/T/l3rANv3Mu4ptGLzR/NiPxtX+DxiVqtc/7lCRYhp7JUZ2bNuGtPVz25GecNuMR5BOAZGSpZhH/t43r07ZRQ0tn+71+qD3+4Z3wnVgY3XtNX8yhIw0H1PvTWbDEnI73RpxmdYMNgbfYghthz9RuDLYR8GxDTBojRlsONos5ghBKsMcllih2aHqqL/9jlPdv9Y/ByQznHYMvGvTY/P8LV348e+nfmi3mz/8T0Azfd8iZE5cPlFmxjRpoxV5hSnvo0asD1jV+WOqMzs5bX4NKg+fr1DPH8wn9vV/T0a+e4jCGx1pSAaBemlTxwh1qvY8b/clg4T7Sa1q/PXOAHeHqbBJe23JqulR3c2fRzYEJ3vYhRBpL/2hbN62CdsCz+xLBTS/rv2Dt/OZRFtw71WpSh8G0b5VJzoytHaTzC8ESSw/Gc07G9915PhEhOXD/MvxMT68LZvNSB3USyvuUcTnBZytyUppXxky13aKP2OU6IWykVdVMbiXXQ4EZHyEamUfB2TH2C9KyC3f58ZDsynqdDS3lsI1J4mMEO3Cj303nt3g5AX/iSYVqIw+i77L7zahpsj8AYxqdwNW2M8lZ+ikfsDHR1JtUuZ4R+pqHC6efltMcSQvnTEywH7ymgAtX2BfPa/BiKrcZKNe6wu7o4re7hI65mCWnkvp+r3ZVUVDf+oEch++3Nzxbx1lUp2+IyHWCAlXquD7raMld0yUhjweDSG8saOivIBFH4nUv6Bd2cepjeiRMVXnxEFLPVhTnGbo++MkQeAFq+BVvPMWp027j3hbsIQItl0gSB8s/qop7pGSln7GTXOCtpYE9ETtP1hop6bGbEwrrK1dmYUgtel3lUPAPadnYOd91mdPCyYubEhmfWQloUhPzpPoLQtRorSQc/5BBFRjUHOEx6XBPSuZNp1zGDFKQ0ZI69fOSR4esZR3OjOV3qOhiRzf+vg4vgd5GNaT47VHf5IP35poFSbHzBlE8393zkx2M+cA1PdRgMm9QkBYjm0KbA76BTR+bOmEXzFigpr9fwGgdrpIk+beYpKgvFoivusMnoexQL5NnfFE1B2w2dIvzEwSbmfC2MDMH68KIxwfvij0RfLfmbo/AkorHqEgOnhD0ZhW5T1k6Elj2qhQ3lMZVbHmXdOQCrpHjzIFOvSyIvyF3TxYxxfbkb6Teu5l7xrWbT0dxUCG3Yx/TLHV81rUPZ2O8cYGoGlRX2D2A4sgKhTN6+vDFUsjoemSmItrlF4kzX0/f1vZ87hCzr0wOA4+I3kdpachP6etP+hz2C9ZRlC+ANPVdqgZoIzjLuXNbefK+lLghstC9kBkJj87D28uI40e776H10DNmaJJNlLYi8cBNhGxnokJCP3Jre2VH/TgTSwYikIdFawwo5ZKcIRrRpHnoVQ+4tnpMJo8OywcyF0bhLk4ukJht3xC8l/IW9TmdHupTTi2ptL9amq5ObGWtkhx8Z3IJTlPNIJzjOXcCakzz1OTSgbBxqmWk3p2WNyvMKUPQpn7KKmyezXFVCQoOyWu/IL5TR1uQNbX5+NavXpzQd1C76gHeCdOQUpyghrKYb1UerI5Uj6UQVec/eHCoPTa9C+Dl64wgDfoIxiQFChfoJLjOq8oJSba+g+nj0YIzUNlJuYYQra+M7uC95DcTk/GSRnAd+FJWTg0kKOcb24Lswqj1qvVv+dK4T0HwippTi84nfV6us3i+MB6ricfvFzMwFR8TYUi5OZ6GaGPSyfPNB67OYUhnL/qIOS+4yWsBGd4HSLc2xnMi6AkkEujW8LtFrg67zRJIdpvDj27HZrOA3mlQqjGvMPrGZAV2shoJq25PMYfADmNBpPS08T6uu3XWH3rbGN4KNRXz555uJG3YE4UVmmWbn+OFh/vZBVua3sC4fa0RY/T9ZcaIDcXh/dJqVwgvy21ECs4yrFaTotn8t7ahUDs8HUuZFzWHlUPap2OnSBc4EtolcQajR3/pNisFKukXeOmqp3rtjKpvAiu7M1ScKvu3x/WQ/698NTyXqc0UdbFmJaRl8+yHK7+tVKkGz8Xv4Xd3d/nHo0UcA3XVIO+mF/zHlz24T/SpFKtT4Zahx4sa3cmrTyZ4VRr3g12kARfnqTZ5APPlr4bIXSwX25PjggMlh1YFSoIxdCtLBt/ywEtfDTis5YhFW61IgbHBWVe06Q47k/urn4Y9aD+V1+Zu9hAfllvBbneOE5QupmFsSZ+RB3rDJAGrNE7FU1qYgZ+Rr9LEEZOTK6Oiy7mRquAeJUqexfOhcCzu/n4t2+IoXEfk/qKAnB+Y9aBUXkjIO1zoorKq8X4eElKYjdTXHzQ74AftmxVCE2Xyh5JwKyJi28/vEWhta1APCt3ZcZwxH5yMS/cZ9/d5IOZXDTDNcEZ3jAOKLqhM1+VrpotVtPEDqekacVtsEU6goYw0rGgxIYByKS3pHl1uHVFLQ4vRXbE5fHk0plqJZfgyPySZV2l7uu3RBvoIkAUJ0KsHt2WphDXTeQMABBUIv2XekAfbWz0X9JiQuUcucZ+VXj+KLSdYOU+5EvAfxwsAOvR6veoARxULCDCvVWqalPGVkYE1/NPPs3MeuokNMnyeguD3Lp97khjA8GVoVTTPaVL81bA9v5ynhJWZsQw5aE3IsxhYCyWiOD6sxU+3u40g9UNFs/sPm9Mvx4e2Cdg4TgE22iZXbPzOXMiqlAe97rVikv+dqdHf3r6ucaDo0SPhk3tqpqN+OFprln/GBPgIeHujJQNSk9GEJWNbbjSu9yxYFlNQagUgTzVrA/j88LCWn5gBZ5aUiyumfG/F0dqatYFXgkVdoEqcSnuKx6YIb1h9hBqidJiaKjQD+icrondO1S/W5krERlll3x5M7EdYN+LhybQJVp5EeAyhjPmslNlUfD211pyLKZk4P70ysE7sOG28/P8IUxhZp3jD59f3fiQpE6y/Mwu5pUVrs8XhR2Z2VX89ZRmmLdWPc19L0lGORSXccRunA9uXjPkx7YzAdt7YLs6ly3RTe6W+9bioHb4SqB83vBRHEfHZ8vWLQy5hXuctkJxPl4TiMjp+xdkXhVWP5pBD96MIilpDCfsKoyOJ0+934LfIZTv++juhdxbpexxMUr4s4Qz4JAo3DVNBcHxgLaICQ0t8r6haXJI93dEvn5Qu9j2Z2jFozZkWhNud25oeJd6GPSh2oAq9xOQFfZRIdQwqFbsKbIU07FCJ4Nz6wm7k1PmWD/MO3nKIbSkxLxp1dM+3XxMu4tJ+evqmBftiXk8C9ro6hh7zJCJCpkYwjiI9sEQMBY/gCI5gPvlF0iHtk3510U7MYYD50wkgHBGOeFWMtTKrG4wc00RZ//LpE051SjzMaPps9efneg3XJyj0Mbn7Qd/mEVTSfebTlagI0/9M/cLeQEbYCHz9LZfFXwJBQQLuuuALlhUXL8OuyX1fHPGWT7rkXJIpQx4Fb7uHBMkPkx3uaHjLhyrxmARmVmhQRo/m8xkXJQH0uU6RSy2eKK6k8sMgxKNB/8S5ajSMsrFy0Qahwq0dl+Owb+nWmEvYp3+Jkn4ZYEKaGoLZrM2/MpeSqKeAkDxhvJM5FdIYv2LLXTDRMQgQfZfaXiGWvKqBFoNj18qjEUC0L4MrMmdHZ2rRBl4YEUF3X9G8ohT7R4OiFyh5abnCfNJfwxkLNcojRvgX5GnZZ+wGqNJfmpL/wytyaSU0goIGrVXIMhbKjPHm+KX/oyVOY0zPK0AfKFwYw9FpUw0Q/lxcGTCskYSYsr/q9nc816Dkote8h3PiAHTCRWBRZiA0S0d4RNKvPSwYMS55yQ/wtkei7wfwRUwwBIj3+CnWJzkOvbGGdGfqV8HRB1xyBw+djXRPigKiGHcbtMQHi25ZL8Ckq53/x+2Et24YpEBQjZupQj0cITqJ6Ld42yZ0qMnx5XgGYyzTuaa544pgBy+ba1fIJsGm9n6m7r5J9hodylpIr7JZAlT8Gu26D1wcJb8De9JkJ2gZWrxuwt03zEPWF5NHn1yt8QLE5PUmYeaO9VCtZHDfXgR4nZ+Fqvyzu+ML2HRjKYeoC9EKA2u58oEY0QAAB5wABMDHdwNVIIAABvo8AAdXgADMDu6/gD319fL5wAxAcrDwAAAABLeMAieDFEL68Mzh2wA6zKAAAA==";

/* ============================================================
   DESIGN TOKENS — identidade visual PortHealth
   Paleta: azul acinzentado / azul petróleo / cinza claro / branco,
   com laranja usado apenas como cor de destaque (nunca como base).
   Os nomes internos "green/amber/red" foram mantidos no código
   para não precisar tocar em cada tela que os usa, mas os valores
   abaixo já não são verde/vermelho — são tons da paleta PortHealth:
   "green" (neutro/positivo) -> petróleo, "amber" (atenção) -> laranja
   suave, "red" (crítico) -> laranja sólido com texto branco.
   ============================================================ */
const C = {
  orange: "#F26522",
  orangeDark: "#C24F16",
  orangeSoft: "#FBE4D8",
  ink: "#1F2E38",
  gray700: "#48606D",
  gray500: "#7C919C",
  gray300: "#CCD8DD",
  gray100: "#F1F5F7",
  white: "#FFFFFF",
  petrol: "#2F4858",
  petrolDark: "#1C2B34",
  petrolSoft: "#E4EBEE",
  green: "#2F4858",
  greenSoft: "#E4EBEE",
  amber: "#C24F16",
  amberSoft: "#FBE4D8",
  red: "#FFFFFF",
  redSoft: "#F26522",
};

const FONT_STACK = "'Poppins', 'Inter', system-ui, sans-serif";

/* ============================================================
   CATÁLOGOS DE REFERÊNCIA (não são dados cadastrados — fazem
   parte da lógica do sistema, como uma tabela de CIDs ou um
   template de processo)
   ============================================================ */
const CID_LABELS = {
  "M54": "M54 — Dorsalgia",
  "S93": "S93 — Entorse de tornozelo",
  "F41": "F41 — Transtorno de ansiedade",
  "F32": "F32 — Episódio depressivo",
  "J11": "J11 — Influenza",
  "S52": "S52 — Fratura do antebraço",
  "M75": "M75 — Lesão do ombro",
  "K29": "K29 — Gastrite",
};
const SAUDE_MENTAL_CIDS = ["F41", "F32"];

const STEP_TEMPLATE = [
  "Receber atestado",
  "Responder e-mail do RH",
  "Verificar critérios (13 dias / CID saúde mental)",
  "Encaminhar Médico do Trabalho",
  "Enviar e-mail (RH e Gestor)",
  "Arquivar atestado",
  "Agendar retorno",
  "Criar eventos na agenda (Saúde Ocup. / RH / Gestor)",
  "Contato com colaborador",
  "Finalizar processo",
];

const BODY_REGIONS = {
  M54: "coluna", S93: "tornozelo", F41: "mental", F32: "mental",
  J11: "respiratorio", S52: "braco", M75: "ombro", K29: "abdomen",
};

/* ============================================================
   ESTADO INICIAL — sistema em branco, pronto para uso real.
   Nenhum colaborador, atestado, retorno, ASO ou processo é
   pré-cadastrado. Tudo é alimentado via Importação de Dados ou
   pelo uso diário do sistema.
   ============================================================ */
const INITIAL_COLABORADORES = [];
const INITIAL_ATESTADOS = [];
const INITIAL_RETORNOS = [];
const INITIAL_ASOS = [];
const INITIAL_PROCESSOS = [];

const FALLBACK_EMP = { matricula: "", nome: "Colaborador não encontrado", funcao: "—", setor: "—", gestor: "", telefone: "", email: "", genero: "" };

function makeEmpById(colaboradores) {
  return (matricula) => colaboradores.find((c) => c.matricula === matricula) || FALLBACK_EMP;
}

function diffDays(a, b) {
  return Math.round((new Date(b) - new Date(a)) / 86400000) + 1;
}

function computeAsoStatus(diasRestantes) {
  if (diasRestantes === null || diasRestantes === undefined) return "Sem registro";
  return diasRestantes < 0 ? "Vencido" : diasRestantes <= 30 ? "Próximo do vencimento" : "Em dia";
}

/* ============================================================
   SMALL UI PRIMITIVES
   ============================================================ */
function Card({ children, className = "", ...p }) {
  return (
    <div
      className={`bg-white rounded-2xl border border-[${C.gray300}] shadow-[0_1px_2px_rgba(35,37,38,0.04)] ${className}`}
      style={{ borderColor: C.gray300 }}
      {...p}
    >
      {children}
    </div>
  );
}

function Pill({ children, tone = "gray" }) {
  const tones = {
    gray: { bg: C.gray100, fg: C.gray700 },
    orange: { bg: C.orangeSoft, fg: C.orangeDark },
    green: { bg: C.greenSoft, fg: C.green },
    amber: { bg: C.amberSoft, fg: C.amber },
    red: { bg: C.redSoft, fg: C.red },
  }[tone];
  return (
    <span
      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-medium"
      style={{ background: tones.bg, color: tones.fg }}
    >
      {children}
    </span>
  );
}

function PrimaryButton({ children, className = "", disabled, ...p }) {
  return (
    <button
      disabled={disabled}
      className={`inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold text-white transition-all hover:brightness-105 active:scale-[0.98] disabled:opacity-40 disabled:pointer-events-none ${className}`}
      style={{ background: C.orange }}
      {...p}
    >
      {children}
    </button>
  );
}

function GhostButton({ children, className = "", ...p }) {
  return (
    <button
      className={`inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold transition-all hover:bg-[${C.gray100}] active:scale-[0.98] ${className}`}
      style={{ color: C.gray700, border: `1px solid ${C.gray300}` }}
      {...p}
    >
      {children}
    </button>
  );
}

function Field({ label, children }) {
  return (
    <label className="flex flex-col gap-1.5 text-sm">
      <span className="font-medium" style={{ color: C.gray700 }}>{label}</span>
      {children}
    </label>
  );
}

const inputCls = "px-3 py-2.5 rounded-xl text-sm bg-white outline-none focus:ring-2 transition-shadow";
const inputStyle = { border: `1px solid ${C.gray300}`, color: C.ink };

function SectionTitle({ eyebrow, title, action }) {
  return (
    <div className="flex items-end justify-between mb-5 flex-wrap gap-3">
      <div>
        {eyebrow && (
          <div className="text-xs font-semibold tracking-wider uppercase mb-1" style={{ color: C.orange }}>
            {eyebrow}
          </div>
        )}
        <h1 className="text-2xl font-bold" style={{ color: C.ink }}>{title}</h1>
      </div>
      {action}
    </div>
  );
}

function EmptyState({ icon: Icon = Inbox, title, subtitle }) {
  return (
    <div className="flex flex-col items-center justify-center py-12 text-center gap-2.5">
      <div className="w-12 h-12 rounded-full flex items-center justify-center" style={{ background: C.gray100 }}>
        <Icon size={20} color={C.gray500} />
      </div>
      <div className="text-sm font-semibold" style={{ color: C.ink }}>{title}</div>
      {subtitle && <div className="text-xs max-w-sm" style={{ color: C.gray500 }}>{subtitle}</div>}
    </div>
  );
}

/* ============================================================
   WORDMARK — official PortHealth logo (provided by the user,
   used unmodified) alongside the PortHealth text label
   ============================================================ */
function Wordmark({ size = "md" }) {
  const big = size === "lg";
  return (
    <div className="flex items-center gap-3 select-none">
      <img src={PORTHEALTH_LOGO} alt="PortHealth" style={{ height: big ? 34 : 24, width: "auto" }} draggable={false} />
      <div className="w-px self-stretch my-0.5" style={{ background: C.gray300 }} />
      <div className="leading-none">
        <div className={`${big ? "text-base" : "text-sm"} font-black tracking-tight`} style={{ color: C.ink }}>
          PortHealth
        </div>
        <div className={`${big ? "text-[11px]" : "text-[10px]"}`} style={{ color: C.gray500 }}>
          Saúde Ocupacional
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   ILLUSTRAÇÃO DE FUNDO — terminal portuário estilizado (arte
   vetorial original, na paleta PortHealth), usada como plano de
   fundo da tela de login
   ============================================================ */
function PortBackground() {
  return (
    <svg viewBox="0 0 1600 900" preserveAspectRatio="xMidYMid slice" className="absolute inset-0 w-full h-full" xmlns="http://www.w3.org/2000/svg">
      <defs>
        <linearGradient id="sky" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor="#16232B" />
          <stop offset="60%" stopColor="#28414F" />
          <stop offset="100%" stopColor="#3A5867" />
        </linearGradient>
        <linearGradient id="water" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor="#2C4552" />
          <stop offset="100%" stopColor="#16232B" />
        </linearGradient>
        <linearGradient id="glow" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor="#F26522" stopOpacity="0.35" />
          <stop offset="100%" stopColor="#F26522" stopOpacity="0" />
        </linearGradient>
      </defs>

      <rect x="0" y="0" width="1600" height="560" fill="url(#sky)" />
      <rect x="0" y="420" width="1600" height="160" fill="url(#glow)" />
      <rect x="0" y="560" width="1600" height="340" fill="url(#water)" />
      <path d="M0 566 Q 200 550 400 566 T 800 566 T 1200 566 T 1600 566" stroke="#7C919C" strokeOpacity="0.25" strokeWidth="3" fill="none" />
      <path d="M0 600 Q 220 584 440 600 T 880 600 T 1320 600 T 1600 600" stroke="#7C919C" strokeOpacity="0.18" strokeWidth="3" fill="none" />

      {/* guindastes portuários */}
      <g opacity="0.9">
        <rect x="230" y="330" width="10" height="230" fill="#16232B" />
        <rect x="120" y="330" width="10" height="230" fill="#16232B" />
        <polygon points="110,335 250,335 235,300 125,300" fill="#16232B" />
        <rect x="230" y="230" width="10" height="90" fill="#16232B" />
        <line x1="235" y1="240" x2="120" y2="330" stroke="#16232B" strokeWidth="8" />
        <line x1="235" y1="240" x2="420" y2="290" stroke="#16232B" strokeWidth="8" />
      </g>
      <g opacity="0.85">
        <rect x="1310" y="300" width="10" height="260" fill="#16232B" />
        <rect x="1180" y="300" width="10" height="260" fill="#16232B" />
        <polygon points="1170,305 1330,305 1315,265 1185,265 " fill="#16232B" />
        <rect x="1310" y="190" width="10" height="80" fill="#16232B" />
        <line x1="1315" y1="200" x2="1180" y2="300" stroke="#16232B" strokeWidth="8" />
        <line x1="1315" y1="200" x2="1540" y2="255" stroke="#16232B" strokeWidth="8" />
      </g>

      {/* contêineres empilhados */}
      <g>
        <rect x="60" y="600" width="130" height="70" rx="4" fill="#2F4858" />
        <rect x="200" y="600" width="130" height="70" rx="4" fill="#48606D" />
        <rect x="60" y="535" width="130" height="60" rx="4" fill="#7C919C" />
        <rect x="340" y="610" width="150" height="60" rx="4" fill="#2F4858" />
        <rect x="500" y="600" width="120" height="70" rx="4" fill="#7C919C" />
        <rect x="500" y="535" width="120" height="60" rx="4" fill="#48606D" />

        <rect x="900" y="600" width="140" height="70" rx="4" fill="#48606D" />
        <rect x="1050" y="600" width="120" height="70" rx="4" fill="#2F4858" />
        <rect x="900" y="535" width="140" height="60" rx="4" fill="#7C919C" />
        <rect x="1350" y="610" width="150" height="60" rx="4" fill="#48606D" />
        <rect x="1510" y="600" width="90" height="70" rx="4" fill="#2F4858" />
      </g>

      <rect x="0" y="0" width="1600" height="900" fill="#16232B" opacity="0.18" />
    </svg>
  );
}

/* ============================================================
   LOGIN SCREEN — identidade PortHealth
   ============================================================ */
function LoginScreen({ onLogin }) {
  const [stage, setStage] = useState(0);
  useEffect(() => {
    const t1 = setTimeout(() => setStage(1), 250);
    const t2 = setTimeout(() => setStage(2), 1000);
    return () => { clearTimeout(t1); clearTimeout(t2); };
  }, []);

  return (
    <div className="min-h-screen w-full relative overflow-hidden flex items-center justify-center" style={{ fontFamily: FONT_STACK, background: C.petrolDark }}>
      <PortBackground />
      <div className="absolute inset-0" style={{ background: "linear-gradient(180deg, rgba(22,35,43,0.35) 0%, rgba(22,35,43,0.68) 65%, rgba(22,35,43,0.85) 100%)" }} />

      <div className="relative z-10 flex flex-col items-center px-6 w-full">
        <div
          className="transition-all duration-[900ms] ease-out"
          style={{
            opacity: stage >= 1 ? 1 : 0,
            transform: stage >= 1 ? "translateY(0) scale(1)" : "translateY(14px) scale(0.94)",
          }}
        >
          <div className="bg-white rounded-2xl px-8 py-6 shadow-2xl">
            <img src={PORTHEALTH_LOGO} alt="PortHealth" style={{ width: 220, height: "auto" }} draggable={false} />
          </div>
        </div>

        <div
          className="mt-8 w-[340px] max-w-full bg-white rounded-2xl p-7 shadow-2xl transition-all duration-700 ease-out"
          style={{
            opacity: stage >= 2 ? 1 : 0,
            transform: stage >= 2 ? "translateY(0)" : "translateY(18px)",
            pointerEvents: stage >= 2 ? "auto" : "none",
          }}
        >
          <form
            className="flex flex-col gap-3.5"
            onSubmit={(e) => { e.preventDefault(); onLogin(); }}
          >
            <Field label="E-mail">
              <input type="email" placeholder="seu.nome@porthealth.com" className={inputCls} style={inputStyle} required />
            </Field>
            <Field label="Senha">
              <input type="password" placeholder="••••••••" className={inputCls} style={inputStyle} required />
            </Field>
            <PrimaryButton type="submit" className="justify-center mt-2">
              Entrar <ChevronRight size={16} />
            </PrimaryButton>
          </form>
        </div>

        <div
          className="mt-6 text-xs transition-opacity duration-700"
          style={{ color: "rgba(255,255,255,0.75)", opacity: stage >= 2 ? 1 : 0 }}
        >
          Sistema de Gestão de Saúde Ocupacional
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   TELA DE CARREGAMENTO — logomarca, navio navegando sobre ondas
   suaves e mensagens de progresso, na identidade PortHealth
   ============================================================ */
function LoadingScreen({ onDone }) {
  const messages = [
    "Preparando ambiente…",
    "Carregando colaboradores…",
    "Verificando exames…",
    "Organizando indicadores…",
    "Bem-vindo ao PortHealth.",
  ];
  const [step, setStep] = useState(0);

  useEffect(() => {
    const stepDuration = 700;
    const timers = messages.map((_, i) => setTimeout(() => setStep(i), i * stepDuration));
    const doneTimer = setTimeout(onDone, messages.length * stepDuration + 500);
    return () => { timers.forEach(clearTimeout); clearTimeout(doneTimer); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const pct = Math.min(100, Math.round(((step + 1) / messages.length) * 100));

  return (
    <div
      className="min-h-screen w-full flex flex-col items-center justify-center relative overflow-hidden"
      style={{ background: `linear-gradient(180deg, ${C.petrolDark} 0%, ${C.petrol} 100%)`, fontFamily: FONT_STACK }}
    >
      <div className="bg-white rounded-2xl px-8 py-6 shadow-2xl mb-10">
        <img src={PORTHEALTH_LOGO} alt="PortHealth" style={{ width: 200, height: "auto" }} draggable={false} />
      </div>

      <div className="w-72 h-24 mb-8">
        <svg viewBox="0 0 260 100" className="w-full h-full" xmlns="http://www.w3.org/2000/svg">
          <path stroke="#7C919C" strokeWidth="3" fill="none" opacity="0.5">
            <animate
              attributeName="d"
              dur="3.2s"
              repeatCount="indefinite"
              values="M0 74 Q 32 62 65 74 T 130 74 T 195 74 T 260 74;
                      M0 74 Q 32 82 65 74 T 130 74 T 195 74 T 260 74;
                      M0 74 Q 32 62 65 74 T 130 74 T 195 74 T 260 74"
            />
          </path>
          <path stroke="#48606D" strokeWidth="3" fill="none" opacity="0.35">
            <animate
              attributeName="d"
              dur="4s"
              repeatCount="indefinite"
              values="M0 86 Q 32 76 65 86 T 130 86 T 195 86 T 260 86;
                      M0 86 Q 32 94 65 86 T 130 86 T 195 86 T 260 86;
                      M0 86 Q 32 76 65 86 T 130 86 T 195 86 T 260 86"
            />
          </path>
          <g>
            <animateTransform attributeName="transform" type="translate" dur="2.6s" repeatCount="indefinite" values="0 0; 0 -4; 0 0" additive="sum" />
            <polygon points="40,62 165,62 150,76 55,76" fill="#F1F5F7" />
            <rect x="92" y="44" width="32" height="20" rx="2" fill="#2F4858" />
            <rect x="101" y="30" width="4" height="16" fill="#7C919C" />
            <rect x="62" y="58" width="14" height="9" fill="#F26522" opacity="0.9" />
          </g>
        </svg>
      </div>

      <div className="w-72 h-1.5 rounded-full overflow-hidden mb-4" style={{ background: "rgba(255,255,255,0.18)" }}>
        <div className="h-full rounded-full transition-all duration-500 ease-out" style={{ width: `${pct}%`, background: C.orange }} />
      </div>

      <div className="text-sm font-medium" style={{ color: "rgba(255,255,255,0.92)" }}>
        {messages[step]}
      </div>
    </div>
  );
}

/* ============================================================
   FOOTER
   ============================================================ */
function Footer() {
  return (
    <footer className="mt-auto py-5 px-6 flex items-center justify-between flex-wrap gap-2 border-t" style={{ borderColor: C.gray300, background: C.white }}>
      <img src={PORTHEALTH_LOGO} alt="PortHealth" style={{ height: 18, width: "auto" }} draggable={false} />
      <div className="text-xs" style={{ color: C.gray500 }}>
        © {new Date().getFullYear()} PortHealth — Sistema de Gestão de Saúde Ocupacional
      </div>
    </footer>
  );
}

/* ============================================================
   NAV
   ============================================================ */
const NAV_ITEMS = [
  { key: "dashboard", label: "Dashboard", icon: LayoutDashboard },
  { key: "atestados", label: "Cadastro de Atestados", icon: FileText },
  { key: "retornos", label: "Agenda de Retornos", icon: CalendarClock },
  { key: "asos", label: "ASOs", icon: BadgeCheck },
  { key: "checklist", label: "Checklist de Processos", icon: ListChecks },
  { key: "ficha", label: "Ficha do Colaborador", icon: UserRound },
  { key: "relatorios", label: "Relatórios", icon: BarChart3 },
  { key: "importacao", label: "Importação de Dados", icon: Upload, adminOnly: true },
  { key: "config", label: "Configurações", icon: Settings, adminOnly: true },
];

function TopNav({ page, setPage, role, onLogout, atestados, retornos, asos, processos, colaboradores, syncStatus, onRetrySync }) {
  const [notifOpen, setNotifOpen] = useState(false);
  const [profileOpen, setProfileOpen] = useState(false);
  const empById = makeEmpById(colaboradores);

  const hoje = "2026-07-12";
  const retornosHoje = retornos.filter((r) => r.dataPrevista === hoje && !r.concluido).length;
  const criticos = atestados.filter((a) => a.dias > 13 && a.status !== "Arquivado").length;
  const asosVencidos = asos.filter((a) => a.status === "Vencido");
  const asosProximos = asos.filter((a) => a.status === "Próximo do vencimento");
  const pendentes = processos.filter((p) => p.steps.some((s) => !s.done)).length;

  const notifs = [
    retornosHoje > 0 && { text: `${retornosHoje} retorno(s) previsto(s) para hoje`, tone: "orange" },
    criticos > 0 && { text: `${criticos} caso(s) crítico(s) (acima de 13 dias)`, tone: "red" },
    asosVencidos.length > 0 && { text: `${asosVencidos.length} ASO(s) vencido(s)${asosVencidos[0] ? " — " + empById(asosVencidos[0].colaboradorId).nome : ""}`, tone: "red" },
    asosProximos.length > 0 && { text: `${asosProximos.length} ASO(s) próximo(s) do vencimento`, tone: "orange" },
    pendentes > 0 && { text: `${pendentes} processo(s) aguardando conclusão`, tone: "orange" },
  ].filter(Boolean);

  return (
    <div className="sticky top-0 z-30 bg-white border-b" style={{ borderColor: C.gray300 }}>
      <div className="px-6 h-16 flex items-center justify-between gap-6">
        <Wordmark />
        <nav className="hidden lg:flex items-center gap-1 overflow-x-auto">
          {NAV_ITEMS.filter((n) => !n.adminOnly || role === "Administrador").map((item) => {
            const Icon = item.icon;
            const active = page === item.key;
            return (
              <button
                key={item.key}
                onClick={() => setPage(item.key)}
                className="flex items-center gap-1.5 px-3 py-2 rounded-lg text-[13px] font-medium whitespace-nowrap transition-colors"
                style={{
                  color: active ? C.orange : C.gray700,
                  background: active ? C.orangeSoft : "transparent",
                }}
              >
                <Icon size={15} />
                {item.label}
              </button>
            );
          })}
        </nav>
        <div className="flex items-center gap-3 relative">
          {syncStatus === "saving" && (
            <span className="hidden sm:flex items-center gap-1.5 text-xs" style={{ color: C.gray500 }}>
              <RefreshCw size={13} className="animate-spin" /> Salvando...
            </span>
          )}
          {syncStatus === "saved" && (
            <span className="hidden sm:flex items-center gap-1.5 text-xs" style={{ color: C.petrol }}>
              <Cloud size={13} /> Dados salvos
            </span>
          )}
          {syncStatus === "error" && (
            <button onClick={onRetrySync} className="hidden sm:flex items-center gap-1.5 text-xs font-semibold" style={{ color: C.orangeDark }}>
              <CloudOff size={13} /> Erro ao salvar — tentar novamente
            </button>
          )}
          <button
            onClick={() => { setNotifOpen((v) => !v); setProfileOpen(false); }}
            className="relative w-9 h-9 rounded-full flex items-center justify-center hover:bg-[#F4F5F6]"
          >
            <Bell size={18} color={C.gray700} />
            {notifs.length > 0 && <span className="absolute top-1.5 right-1.5 w-2 h-2 rounded-full" style={{ background: C.orange }} />}
          </button>
          {notifOpen && (
            <div className="absolute right-16 top-12 w-80 bg-white rounded-xl border shadow-lg p-2 z-40" style={{ borderColor: C.gray300 }}>
              {notifs.length === 0 && <div className="p-3 text-sm" style={{ color: C.gray500 }}>Nenhuma pendência no momento.</div>}
              {notifs.map((n, i) => (
                <div key={i} className="flex items-start gap-2 p-2.5 rounded-lg hover:bg-[#F4F5F6]">
                  <AlertTriangle size={15} style={{ color: n.tone === "red" ? C.red : C.orange, marginTop: 1 }} />
                  <span className="text-sm" style={{ color: C.ink }}>{n.text}</span>
                </div>
              ))}
            </div>
          )}
          <button
            onClick={() => { setProfileOpen((v) => !v); setNotifOpen(false); }}
            className="flex items-center gap-2 pl-2 pr-1 py-1 rounded-full hover:bg-[#F4F5F6]"
          >
            <div className="w-8 h-8 rounded-full flex items-center justify-center text-xs font-bold text-white" style={{ background: C.gray700 }}>
              AS
            </div>
            <ChevronDown size={14} color={C.gray500} />
          </button>
          {profileOpen && (
            <div className="absolute right-0 top-12 w-56 bg-white rounded-xl border shadow-lg p-3 z-40" style={{ borderColor: C.gray300 }}>
              <div className="text-sm font-semibold" style={{ color: C.ink }}>Ana Souza</div>
              <div className="text-xs mb-3" style={{ color: C.gray500 }}>{role} · Saúde Ocupacional</div>
              <button
                onClick={onLogout}
                className="w-full flex items-center gap-2 px-2.5 py-2 rounded-lg text-sm font-medium hover:bg-[#F4F5F6]"
                style={{ color: C.red }}
              >
                <LogOut size={15} /> Sair
              </button>
            </div>
          )}
        </div>
      </div>
      <div className="lg:hidden px-6 pb-3 flex gap-1 overflow-x-auto">
        {NAV_ITEMS.filter((n) => !n.adminOnly || role === "Administrador").map((item) => (
          <button
            key={item.key}
            onClick={() => setPage(item.key)}
            className="px-3 py-1.5 rounded-lg text-xs font-medium whitespace-nowrap"
            style={{ color: page === item.key ? C.orange : C.gray700, background: page === item.key ? C.orangeSoft : C.gray100 }}
          >
            {item.label}
          </button>
        ))}
      </div>
    </div>
  );
}

/* ============================================================
   DASHBOARD
   ============================================================ */
function Dashboard({ atestados, retornos, asos, processos, colaboradores }) {
  const [periodo, setPeriodo] = useState("Mês");
  const empById = makeEmpById(colaboradores);

  const afastados = atestados.filter((a) => a.status !== "Arquivado").length;
  const totalDias = atestados.reduce((s, a) => s + a.dias, 0);
  const criticos = atestados.filter((a) => a.dias > 13).length;
  const encaminhamentos = atestados.filter((a) => a.regraAutomatica).length;
  const retornosHoje = retornos.filter((r) => r.dataPrevista === "2026-07-12" && !r.concluido).length;
  const absenteismo = colaboradores.length > 0 ? ((totalDias / (colaboradores.length * 30)) * 100).toFixed(1) : "0.0";

  const kpis = [
    { label: "Colaboradores afastados", value: afastados, icon: Users },
    { label: "Atestados no período", value: atestados.length, icon: FileText },
    { label: "Total de dias perdidos", value: totalDias, icon: Clock },
    { label: "Índice de absenteísmo", value: `${absenteismo}%`, icon: BarChart3 },
    { label: "Retornos programados", value: retornos.length, icon: CalendarClock },
    { label: "Encaminhamentos ao MT", value: encaminhamentos, icon: BadgeCheck },
    { label: "Casos críticos (+13 dias)", value: criticos, icon: AlertTriangle, alert: true },
  ];

  const setoresList = [...new Set(colaboradores.map((c) => c.setor).filter(Boolean))].sort();
  const setorRanking = setoresList.map((s) => ({
    setor: s.length > 10 ? s.split(" ")[0] : s,
    total: atestados.filter((a) => empById(a.colaboradorId).setor === s).length,
  })).sort((a, b) => b.total - a.total);

  const cidRanking = Object.entries(
    atestados.reduce((acc, a) => { acc[a.cid] = (acc[a.cid] || 0) + 1; return acc; }, {})
  ).map(([cid, total]) => ({ cid, total })).sort((a, b) => b.total - a.total);

  const monthRanking = useMemo(() => {
    const meses = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
    const counts = {};
    atestados.forEach((a) => {
      const m = new Date(a.inicio + "T00:00:00").getMonth();
      counts[m] = (counts[m] || 0) + 1;
    });
    return Object.entries(counts).map(([m, total]) => ({ mes: meses[Number(m)], total })).sort((a, b) => meses.indexOf(a.mes) - meses.indexOf(b.mes));
  }, [atestados]);
  const topMonth = monthRanking.reduce((max, m) => (m.total > (max?.total ?? -1) ? m : max), null);

  const male = colaboradores.filter((e) => e.genero === "M").length;
  const female = colaboradores.filter((e) => e.genero === "F").length;

  const inbox = [
    { icon: CalendarClock, text: `${retornosHoje} retorno(s) programado(s) para hoje`, tone: "orange" },
    { icon: AlertTriangle, text: `${criticos} caso(s) crítico(s) acima de 13 dias`, tone: "red" },
    { icon: BadgeCheck, text: `${asos.filter((a) => a.status !== "Em dia").length} ASO(s) próximos do vencimento ou vencidos`, tone: "amber" },
    { icon: ListChecks, text: `${processos.filter((p) => p.steps.some((s) => !s.done)).length} processo(s) aguardando conclusão`, tone: "gray" },
  ];

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle
        eyebrow="Visão geral"
        title="Dashboard de Saúde Ocupacional"
        action={
          <div className="flex items-center gap-2">
            {["Hoje", "Semana", "Mês", "Ano", "Personalizado"].map((p) => (
              <button
                key={p}
                onClick={() => setPeriodo(p)}
                className="px-3 py-2 rounded-lg text-xs font-semibold transition-colors"
                style={{
                  color: periodo === p ? "white" : C.gray700,
                  background: periodo === p ? C.orange : C.gray100,
                }}
              >
                {p}
              </button>
            ))}
          </div>
        }
      />

      {colaboradores.length === 0 && (
        <Card className="p-5 mb-6 flex items-center gap-3" style={{ background: C.orangeSoft, border: "none" }}>
          <Upload size={18} color={C.orangeDark} />
          <span className="text-sm font-medium" style={{ color: C.orangeDark }}>
            Nenhum colaborador cadastrado ainda. Importe a planilha base em <b>Importação de Dados</b> para começar a usar o sistema.
          </span>
        </Card>
      )}

      <div className="flex flex-wrap gap-3 mb-6">
        <select className={inputCls + " !py-2"} style={inputStyle}>
          <option>Todos os setores</option>
          {setoresList.map((s) => <option key={s}>{s}</option>)}
        </select>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        {kpis.map((k, i) => {
          const Icon = k.icon;
          return (
            <Card key={i} className="p-5">
              <div className="flex items-center justify-between mb-3">
                <div className="w-9 h-9 rounded-lg flex items-center justify-center" style={{ background: k.alert ? C.redSoft : C.orangeSoft }}>
                  <Icon size={17} color={k.alert ? C.red : C.orange} />
                </div>
                {k.alert && k.value > 0 && <Pill tone="red">Atenção</Pill>}
              </div>
              <div className="text-2xl font-bold" style={{ color: C.ink }}>{k.value}</div>
              <div className="text-xs mt-1" style={{ color: C.gray500 }}>{k.label}</div>
            </Card>
          );
        })}
      </div>

      <div className="grid lg:grid-cols-3 gap-5 mb-6">
        <Card className="p-5">
          <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>Distribuição por gênero</div>
          {male + female === 0 ? (
            <EmptyState icon={Users} title="Sem dados de gênero" subtitle="Cadastre o gênero dos colaboradores para ver esta distribuição." />
          ) : (
            <div className="flex flex-col gap-3">
              <div>
                <div className="flex items-center justify-between text-xs mb-1.5" style={{ color: C.gray500 }}>
                  <span>Masculino</span><span>{male}</span>
                </div>
                <div className="flex gap-1 flex-wrap">
                  {Array.from({ length: male }).map((_, i) => (
                    <UserRound key={i} size={20} color={C.orange} />
                  ))}
                </div>
              </div>
              <div>
                <div className="flex items-center justify-between text-xs mb-1.5" style={{ color: C.gray500 }}>
                  <span>Feminino</span><span>{female}</span>
                </div>
                <div className="flex gap-1 flex-wrap">
                  {Array.from({ length: female }).map((_, i) => (
                    <UserRound key={i} size={20} color={C.gray700} />
                  ))}
                </div>
              </div>
            </div>
          )}
        </Card>

        <Card className="p-5">
          <div className="text-sm font-semibold mb-3" style={{ color: C.ink }}>Ranking de setores</div>
          {setorRanking.length === 0 ? (
            <EmptyState title="Sem dados" subtitle="Nenhum setor cadastrado ainda." />
          ) : (
            <ResponsiveContainer width="100%" height={160}>
              <BarChart data={setorRanking} layout="vertical" margin={{ left: 0 }}>
                <XAxis type="number" hide />
                <YAxis dataKey="setor" type="category" width={70} tick={{ fontSize: 11, fill: C.gray700 }} axisLine={false} tickLine={false} />
                <Tooltip cursor={{ fill: C.gray100 }} />
                <Bar dataKey="total" radius={[0, 6, 6, 0]}>
                  {setorRanking.map((_, i) => <Cell key={i} fill={i === 0 && setorRanking[0].total > 0 ? C.orange : C.gray300} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>

        <Card className="p-5">
          <div className="text-sm font-semibold mb-3" style={{ color: C.ink }}>Ranking de CIDs</div>
          {cidRanking.length === 0 ? (
            <EmptyState title="Sem dados" subtitle="Nenhum atestado cadastrado ainda." />
          ) : (
            <ResponsiveContainer width="100%" height={160}>
              <BarChart data={cidRanking} layout="vertical" margin={{ left: 0 }}>
                <XAxis type="number" hide />
                <YAxis dataKey="cid" type="category" width={40} tick={{ fontSize: 11, fill: C.gray700 }} axisLine={false} tickLine={false} />
                <Tooltip cursor={{ fill: C.gray100 }} />
                <Bar dataKey="total" radius={[0, 6, 6, 0]}>
                  {cidRanking.map((_, i) => <Cell key={i} fill={i === 0 ? C.orange : C.gray300} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
      </div>

      <div className="grid lg:grid-cols-3 gap-5">
        <Card className="p-5 lg:col-span-2">
          <div className="text-sm font-semibold mb-3" style={{ color: C.ink }}>Meses com maior quantidade de afastamentos</div>
          {monthRanking.length === 0 ? (
            <EmptyState title="Sem dados" subtitle="Nenhum afastamento cadastrado ainda." />
          ) : (
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={monthRanking}>
                <CartesianGrid vertical={false} stroke={C.gray100} />
                <XAxis dataKey="mes" tick={{ fontSize: 12, fill: C.gray700 }} axisLine={false} tickLine={false} />
                <YAxis tick={{ fontSize: 12, fill: C.gray700 }} axisLine={false} tickLine={false} />
                <Tooltip cursor={{ fill: C.gray100 }} />
                <Bar dataKey="total" radius={[6, 6, 0, 0]}>
                  {monthRanking.map((m, i) => <Cell key={i} fill={topMonth && m.mes === topMonth.mes ? C.orange : C.gray300} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>

        <Card className="p-5">
          <div className="text-sm font-semibold mb-3" style={{ color: C.ink }}>Caixa de entrada</div>
          <div className="flex flex-col gap-2.5">
            {inbox.map((n, i) => {
              const Icon = n.icon;
              const toneColor = { orange: C.orange, red: C.red, amber: C.amber, gray: C.gray500 }[n.tone];
              return (
                <div key={i} className="flex items-start gap-2.5 p-2.5 rounded-xl" style={{ background: C.gray100 }}>
                  <Icon size={15} color={toneColor} style={{ marginTop: 1, flexShrink: 0 }} />
                  <span className="text-xs" style={{ color: C.ink }}>{n.text}</span>
                </div>
              );
            })}
          </div>
        </Card>
      </div>
    </div>
  );
}

/* ============================================================
   CADASTRO DE ATESTADOS
   ============================================================ */
function Atestados({ atestados, addAtestado, colaboradores }) {
  const [form, setForm] = useState({ colaboradorId: "", inicio: "", fim: "", cid: "", status: "Ativo", obs: "" });
  const [showForm, setShowForm] = useState(false);
  const [filterSetor, setFilterSetor] = useState("Todos");
  const [confirmMsg, setConfirmMsg] = useState(null);
  const empById = makeEmpById(colaboradores);

  const dias = form.inicio && form.fim ? Math.max(diffDays(form.inicio, form.fim), 0) : 0;
  const regra = dias > 13 || SAUDE_MENTAL_CIDS.includes(form.cid);
  const setoresList = [...new Set(colaboradores.map((c) => c.setor).filter(Boolean))].sort();

  const submit = (e) => {
    e.preventDefault();
    if (!form.colaboradorId || !form.inicio || !form.fim || !form.cid) return;
    const resultado = addAtestado(form);
    const partes = ["Dashboard", "Ficha do Colaborador", "Relatórios", "Checklist de Processos"];
    if (resultado.retornoCriado) partes.push("Agenda de Retornos");
    setConfirmMsg(`Atestado cadastrado. Atualizado automaticamente: ${partes.join(", ")}.`);
    setTimeout(() => setConfirmMsg(null), 5000);
    setForm({ colaboradorId: "", inicio: "", fim: "", cid: "", status: "Ativo", obs: "" });
    setShowForm(false);
  };

  const filtered = filterSetor === "Todos" ? atestados : atestados.filter((a) => empById(a.colaboradorId).setor === filterSetor);

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle
        eyebrow="Saúde Ocupacional"
        title="Cadastro de Atestados"
        action={
          <PrimaryButton disabled={colaboradores.length === 0} onClick={() => setShowForm((v) => !v)}>
            <Plus size={16} /> Novo atestado
          </PrimaryButton>
        }
      />

      {colaboradores.length === 0 && (
        <Card className="p-5 mb-6 flex items-center gap-3" style={{ background: C.orangeSoft, border: "none" }}>
          <Upload size={18} color={C.orangeDark} />
          <span className="text-sm font-medium" style={{ color: C.orangeDark }}>
            Importe a planilha de colaboradores em <b>Importação de Dados</b> antes de cadastrar atestados.
          </span>
        </Card>
      )}

      {confirmMsg && (
        <div className="flex items-center gap-2.5 p-3 rounded-xl mb-5" style={{ background: C.greenSoft }}>
          <Check size={16} color={C.green} />
          <span className="text-sm font-medium" style={{ color: C.green }}>{confirmMsg}</span>
        </div>
      )}

      {showForm && (
        <Card className="p-6 mb-6">
          <form onSubmit={submit} className="grid md:grid-cols-3 gap-4">
            <Field label="Colaborador">
              <select className={inputCls} style={inputStyle} value={form.colaboradorId} onChange={(e) => setForm({ ...form, colaboradorId: e.target.value })}>
                <option value="">Selecionar...</option>
                {colaboradores.map((e) => <option key={e.matricula} value={e.matricula}>{e.nome} — matrícula {e.matricula}</option>)}
              </select>
            </Field>
            <Field label="Setor">
              <input disabled className={inputCls} style={{ ...inputStyle, background: C.gray100 }} value={form.colaboradorId ? empById(form.colaboradorId).setor : ""} />
            </Field>
            <Field label="Gestor">
              <input disabled className={inputCls} style={{ ...inputStyle, background: C.gray100 }} value={form.colaboradorId ? (empById(form.colaboradorId).gestor || "—") : ""} />
            </Field>
            <Field label="Data de início">
              <input type="date" className={inputCls} style={inputStyle} value={form.inicio} onChange={(e) => setForm({ ...form, inicio: e.target.value })} />
            </Field>
            <Field label="Data de término">
              <input type="date" className={inputCls} style={inputStyle} value={form.fim} onChange={(e) => setForm({ ...form, fim: e.target.value })} />
            </Field>
            <Field label="Quantidade de dias">
              <input disabled className={inputCls} style={{ ...inputStyle, background: C.gray100 }} value={dias} />
            </Field>
            <Field label="CID">
              <select className={inputCls} style={inputStyle} value={form.cid} onChange={(e) => setForm({ ...form, cid: e.target.value })}>
                <option value="">Selecionar...</option>
                {Object.entries(CID_LABELS).map(([k, v]) => <option key={k} value={k}>{v}</option>)}
              </select>
            </Field>
            <Field label="Status">
              <select className={inputCls} style={inputStyle} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>
                <option>Ativo</option><option>Encaminhado</option><option>Arquivado</option>
              </select>
            </Field>
            <Field label="Anexo">
              <div className="flex items-center gap-2 px-3 py-2.5 rounded-xl text-sm" style={{ border: `1px dashed ${C.gray300}`, color: C.gray500 }}>
                <Paperclip size={14} /> Foto ou PDF
              </div>
            </Field>
            <div className="md:col-span-3">
              <Field label="Observações">
                <textarea className={inputCls + " w-full"} style={inputStyle} rows={2} value={form.obs} onChange={(e) => setForm({ ...form, obs: e.target.value })} />
              </Field>
            </div>

            {regra && (form.inicio && form.fim && form.cid) && (
              <div className="md:col-span-3 flex items-center gap-2.5 p-3 rounded-xl" style={{ background: C.redSoft }}>
                <AlertTriangle size={16} color={C.red} />
                <span className="text-sm font-medium" style={{ color: C.red }}>
                  Caso destacado automaticamente — encaminhamento ao Médico do Trabalho necessário.
                </span>
              </div>
            )}

            <div className="md:col-span-3 flex gap-2 justify-end">
              <GhostButton type="button" onClick={() => setShowForm(false)}>Cancelar</GhostButton>
              <PrimaryButton type="submit">Salvar atestado</PrimaryButton>
            </div>
          </form>
        </Card>
      )}

      <Card className="p-5">
        <div className="flex items-center justify-between mb-4">
          <div className="text-sm font-semibold" style={{ color: C.ink }}>Atestados cadastrados</div>
          <select className={inputCls + " !py-1.5"} style={inputStyle} value={filterSetor} onChange={(e) => setFilterSetor(e.target.value)}>
            <option>Todos</option>
            {setoresList.map((s) => <option key={s}>{s}</option>)}
          </select>
        </div>
        {filtered.length === 0 ? (
          <EmptyState icon={FileText} title="Nenhum atestado cadastrado" subtitle="Os atestados lançados aqui aparecem automaticamente no Dashboard, na Ficha do Colaborador e nos Relatórios." />
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="text-left" style={{ color: C.gray500 }}>
                  {["Colaborador", "Setor", "Gestor", "Período", "Dias", "CID", "Status", ""].map((h) => (
                    <th key={h} className="pb-2 font-medium text-xs uppercase tracking-wide">{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filtered.map((a) => {
                  const e = empById(a.colaboradorId);
                  return (
                    <tr key={a.id} className="border-t" style={{ borderColor: C.gray100 }}>
                      <td className="py-3 font-medium" style={{ color: C.ink }}>{e.nome}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{e.setor}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{e.gestor || "—"}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{a.inicio} – {a.fim}</td>
                      <td className="py-3" style={{ color: C.ink }}>{a.dias}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{a.cid}</td>
                      <td className="py-3"><Pill tone={a.status === "Encaminhado" ? "orange" : a.status === "Ativo" ? "amber" : "gray"}>{a.status}</Pill></td>
                      <td className="py-3">{a.regraAutomatica && <Pill tone="red"><AlertTriangle size={11} /> Crítico</Pill>}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </Card>
    </div>
  );
}

/* ============================================================
   AGENDA DE RETORNOS
   ============================================================ */
function Retornos({ retornos, addRetorno, updateRetorno, colaboradores }) {
  const [view, setView] = useState("lista");
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ colaboradorId: "", dataPrevista: "", dataConsulta: "" });
  const empById = makeEmpById(colaboradores);

  const submit = (e) => {
    e.preventDefault();
    if (!form.colaboradorId || !form.dataPrevista) return;
    addRetorno(form);
    setForm({ colaboradorId: "", dataPrevista: "", dataConsulta: "" });
    setShowForm(false);
  };

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle
        eyebrow="Saúde Ocupacional"
        title="Agenda de Retornos"
        action={
          <div className="flex items-center gap-2">
            <GhostButton onClick={() => setView(view === "lista" ? "calendario" : "lista")}>
              {view === "lista" ? <CalendarDays size={16} /> : <List size={16} />}
              {view === "lista" ? "Ver calendário" : "Ver lista"}
            </GhostButton>
            <PrimaryButton disabled={colaboradores.length === 0} onClick={() => setShowForm((v) => !v)}>
              <Plus size={16} /> Novo retorno
            </PrimaryButton>
          </div>
        }
      />

      {colaboradores.length === 0 && (
        <Card className="p-5 mb-6 flex items-center gap-3" style={{ background: C.orangeSoft, border: "none" }}>
          <Upload size={18} color={C.orangeDark} />
          <span className="text-sm font-medium" style={{ color: C.orangeDark }}>
            Importe a planilha de colaboradores em <b>Importação de Dados</b> antes de agendar retornos.
          </span>
        </Card>
      )}

      {showForm && (
        <Card className="p-6 mb-6">
          <form onSubmit={submit} className="grid md:grid-cols-3 gap-4">
            <Field label="Colaborador">
              <select className={inputCls} style={inputStyle} value={form.colaboradorId} onChange={(e) => setForm({ ...form, colaboradorId: e.target.value })}>
                <option value="">Selecionar...</option>
                {colaboradores.map((e) => <option key={e.matricula} value={e.matricula}>{e.nome} — matrícula {e.matricula}</option>)}
              </select>
            </Field>
            <Field label="Data prevista">
              <input type="date" className={inputCls} style={inputStyle} value={form.dataPrevista} onChange={(e) => setForm({ ...form, dataPrevista: e.target.value })} />
            </Field>
            <Field label="Consulta agendada para">
              <input type="date" className={inputCls} style={inputStyle} value={form.dataConsulta} onChange={(e) => setForm({ ...form, dataConsulta: e.target.value })} />
            </Field>
            <div className="md:col-span-3 flex gap-2 justify-end">
              <GhostButton type="button" onClick={() => setShowForm(false)}>Cancelar</GhostButton>
              <PrimaryButton type="submit">Salvar retorno</PrimaryButton>
            </div>
          </form>
        </Card>
      )}

      <div className="grid md:grid-cols-3 gap-4 mb-6">
        <Card className="p-4 flex items-center gap-3">
          <div className="w-10 h-10 rounded-lg flex items-center justify-center" style={{ background: C.orangeSoft }}><Clock size={18} color={C.orange} /></div>
          <div>
            <div className="text-lg font-bold" style={{ color: C.ink }}>{retornos.filter((r) => r.dataPrevista === "2026-07-12").length}</div>
            <div className="text-xs" style={{ color: C.gray500 }}>Retorno(s) para hoje</div>
          </div>
        </Card>
        <Card className="p-4 flex items-center gap-3">
          <div className="w-10 h-10 rounded-lg flex items-center justify-center" style={{ background: C.redSoft }}><X size={18} color={C.red} /></div>
          <div>
            <div className="text-lg font-bold" style={{ color: C.ink }}>{retornos.filter((r) => r.consultaAgendada && !r.compareceu).length}</div>
            <div className="text-xs" style={{ color: C.gray500 }}>Colaborador(es) faltaram</div>
          </div>
        </Card>
        <Card className="p-4 flex items-center gap-3">
          <div className="w-10 h-10 rounded-lg flex items-center justify-center" style={{ background: C.amberSoft }}><AlertTriangle size={18} color={C.amber} /></div>
          <div>
            <div className="text-lg font-bold" style={{ color: C.ink }}>{retornos.filter((r) => !r.concluido).length}</div>
            <div className="text-xs" style={{ color: C.gray500 }}>Retorno(s) pendente(s)</div>
          </div>
        </Card>
      </div>

      {view === "lista" ? (
        <Card className="p-5">
          {retornos.length === 0 ? (
            <EmptyState icon={CalendarClock} title="Nenhum retorno agendado" subtitle="Retornos são criados automaticamente ao cadastrar um atestado, ou manualmente por aqui." />
          ) : (
            <table className="w-full text-sm">
              <thead>
                <tr className="text-left" style={{ color: C.gray500 }}>
                  {["Colaborador", "Setor", "Gestor", "Data prevista", "Consulta", "Compareceu", "Concluído", ""].map((h) => (
                    <th key={h} className="pb-2 font-medium text-xs uppercase tracking-wide">{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {retornos.map((r) => {
                  const e = empById(r.colaboradorId);
                  return (
                    <tr key={r.id} className="border-t" style={{ borderColor: C.gray100 }}>
                      <td className="py-3 font-medium" style={{ color: C.ink }}>{e.nome}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{e.setor}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{e.gestor || "—"}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{r.dataPrevista}</td>
                      <td className="py-3" style={{ color: C.gray700 }}>{r.consultaAgendada ? r.dataConsulta : "Não agendada"}</td>
                      <td className="py-3">
                        <button onClick={() => updateRetorno(r.id, { compareceu: !r.compareceu })}>
                          {r.compareceu ? <Pill tone="green"><Check size={11} /> Sim</Pill> : <Pill tone="red">Não</Pill>}
                        </button>
                      </td>
                      <td className="py-3">{r.concluido ? <Pill tone="green">Concluído</Pill> : <Pill tone="amber">Pendente</Pill>}</td>
                      <td className="py-3">
                        {!r.concluido && (
                          <button
                            onClick={() => updateRetorno(r.id, { concluido: true })}
                            className="text-xs font-semibold"
                            style={{ color: C.orange }}
                          >
                            Concluir
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </Card>
      ) : (
        <Card className="p-6">
          <div className="grid grid-cols-7 gap-2 text-center text-xs font-semibold mb-2" style={{ color: C.gray500 }}>
            {["D", "S", "T", "Q", "Q", "S", "S"].map((d, i) => <div key={i}>{d}</div>)}
          </div>
          <div className="grid grid-cols-7 gap-2">
            {Array.from({ length: 31 }).map((_, i) => {
              const day = i + 1;
              const dateStr = `2026-07-${String(day).padStart(2, "0")}`;
              const events = retornos.filter((r) => r.dataPrevista === dateStr);
              return (
                <div key={i} className="aspect-square rounded-xl p-1.5 flex flex-col" style={{ background: events.length ? C.orangeSoft : C.gray100 }}>
                  <span className="text-[11px] font-semibold" style={{ color: events.length ? C.orangeDark : C.gray500 }}>{day}</span>
                  {events.map((ev) => (
                    <span key={ev.id} className="text-[9px] mt-auto truncate" style={{ color: C.orangeDark }}>{empById(ev.colaboradorId).nome.split(" ")[0]}</span>
                  ))}
                </div>
              );
            })}
          </div>
        </Card>
      )}
    </div>
  );
}

/* ============================================================
   ASOs
   ============================================================ */
function AsosPage({ asos, renewAso, colaboradores }) {
  const [view, setView] = useState("geral");
  const empById = makeEmpById(colaboradores);
  const statusTone = (s) => (s === "Em dia" ? "green" : s === "Próximo do vencimento" ? "amber" : s === "Vencido" ? "red" : "gray");

  const gestoresList = [...new Set(colaboradores.map((c) => c.gestor).filter(Boolean))].sort();
  const grupos = colaboradores.length > 0 ? [...gestoresList, "Sem gestor atribuído"] : [];

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle
        eyebrow="Saúde Ocupacional"
        title="ASOs — Atestados de Saúde Ocupacional"
        action={
          <div className="flex gap-1 p-1 rounded-xl" style={{ background: C.gray100 }}>
            {["geral", "por gestor"].map((v) => (
              <button key={v} onClick={() => setView(v)} className="px-3 py-1.5 rounded-lg text-xs font-semibold capitalize"
                style={{ background: view === v ? "white" : "transparent", color: view === v ? C.orange : C.gray700 }}>
                {v}
              </button>
            ))}
          </div>
        }
      />

      {asos.length === 0 ? (
        <Card className="p-5">
          <EmptyState icon={BadgeCheck} title="Nenhum ASO registrado" subtitle="Assim que colaboradores forem importados, um registro de ASO é criado automaticamente para cada um." />
        </Card>
      ) : view === "geral" ? (
        <Card className="p-5">
          <table className="w-full text-sm">
            <thead>
              <tr className="text-left" style={{ color: C.gray500 }}>
                {["Nome", "Setor", "Gestor", "Último ASO", "Próximo ASO", "Dias restantes", "Status", ""].map((h) => (
                  <th key={h} className="pb-2 font-medium text-xs uppercase tracking-wide">{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {asos.map((a) => {
                const e = empById(a.colaboradorId);
                return (
                  <tr key={a.colaboradorId} className="border-t" style={{ borderColor: C.gray100 }}>
                    <td className="py-3 font-medium" style={{ color: C.ink }}>{e.nome}</td>
                    <td className="py-3" style={{ color: C.gray700 }}>{e.setor}</td>
                    <td className="py-3" style={{ color: C.gray700 }}>{e.gestor || "—"}</td>
                    <td className="py-3" style={{ color: C.gray700 }}>{a.ultimoASO || "—"}</td>
                    <td className="py-3" style={{ color: C.gray700 }}>{a.proximoASO || "—"}</td>
                    <td className="py-3" style={{ color: C.ink }}>{a.diasRestantes ?? "—"}</td>
                    <td className="py-3"><Pill tone={statusTone(a.status)}>{a.status}</Pill></td>
                    <td className="py-3">
                      {a.status !== "Em dia" && (
                        <button onClick={() => renewAso(a.colaboradorId)} className="text-xs font-semibold" style={{ color: C.orange }}>
                          {a.status === "Sem registro" ? "Registrar ASO" : "Renovar ASO"}
                        </button>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </Card>
      ) : (
        <div className="grid md:grid-cols-2 gap-4">
          {grupos.map((g) => {
            const rows = g === "Sem gestor atribuído"
              ? asos.filter((a) => !empById(a.colaboradorId).gestor)
              : asos.filter((a) => empById(a.colaboradorId).gestor === g);
            const emDia = rows.filter((r) => r.status === "Em dia").length;
            const prox = rows.filter((r) => r.status === "Próximo do vencimento").length;
            const venc = rows.filter((r) => r.status === "Vencido").length;
            const semRegistro = rows.filter((r) => r.status === "Sem registro").length;
            return (
              <Card key={g} className="p-5">
                <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>{g}</div>
                <div className="flex gap-3 flex-wrap">
                  <div className="flex-1 p-3 rounded-xl text-center min-w-[70px]" style={{ background: C.greenSoft }}>
                    <div className="text-lg font-bold" style={{ color: C.green }}>{emDia}</div>
                    <div className="text-[11px]" style={{ color: C.green }}>Em dia</div>
                  </div>
                  <div className="flex-1 p-3 rounded-xl text-center min-w-[70px]" style={{ background: C.amberSoft }}>
                    <div className="text-lg font-bold" style={{ color: C.amber }}>{prox}</div>
                    <div className="text-[11px]" style={{ color: C.amber }}>Próximos</div>
                  </div>
                  <div className="flex-1 p-3 rounded-xl text-center min-w-[70px]" style={{ background: C.redSoft }}>
                    <div className="text-lg font-bold" style={{ color: C.red }}>{venc}</div>
                    <div className="text-[11px]" style={{ color: C.red }}>Vencidos</div>
                  </div>
                  <div className="flex-1 p-3 rounded-xl text-center min-w-[70px]" style={{ background: C.gray100 }}>
                    <div className="text-lg font-bold" style={{ color: C.gray700 }}>{semRegistro}</div>
                    <div className="text-[11px]" style={{ color: C.gray700 }}>Sem registro</div>
                  </div>
                </div>
              </Card>
            );
          })}
        </div>
      )}
    </div>
  );
}

/* ============================================================
   CHECKLIST DE PROCESSOS
   ============================================================ */
function Checklist({ processos, atestados, toggleStep, colaboradores }) {
  const [openId, setOpenId] = useState(processos[0]?.id);
  const empById = makeEmpById(colaboradores);
  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle eyebrow="Saúde Ocupacional" title="Checklist de Processos" />
      {processos.length === 0 ? (
        <Card className="p-5">
          <EmptyState icon={ListChecks} title="Nenhum processo em andamento" subtitle="Um checklist é criado automaticamente sempre que um atestado é cadastrado." />
        </Card>
      ) : (
        <div className="flex flex-col gap-3">
          {processos.map((p) => {
            const a = atestados.find((x) => x.id === p.atestadoId);
            if (!a) return null;
            const e = empById(a.colaboradorId);
            const doneCount = p.steps.filter((s) => s.done).length;
            const pct = Math.round((doneCount / p.steps.length) * 100);
            const open = openId === p.id;
            return (
              <Card key={p.id} className="p-5">
                <button className="w-full flex items-center justify-between" onClick={() => setOpenId(open ? null : p.id)}>
                  <div className="flex items-center gap-3 text-left">
                    <div className="w-9 h-9 rounded-lg flex items-center justify-center font-bold text-white text-xs" style={{ background: pct === 100 ? C.green : C.orange }}>
                      {pct}%
                    </div>
                    <div>
                      <div className="text-sm font-semibold" style={{ color: C.ink }}>{e.nome} — {CID_LABELS[a.cid]}</div>
                      <div className="text-xs" style={{ color: C.gray500 }}>{e.setor} · {e.gestor || "—"}</div>
                    </div>
                  </div>
                  <ChevronDown size={16} color={C.gray500} style={{ transform: open ? "rotate(180deg)" : "none", transition: "0.2s" }} />
                </button>
                <div className="mt-3 h-1.5 rounded-full overflow-hidden" style={{ background: C.gray100 }}>
                  <div className="h-full rounded-full transition-all" style={{ width: `${pct}%`, background: pct === 100 ? C.green : C.orange }} />
                </div>
                {open && (
                  <div className="mt-4 grid sm:grid-cols-2 gap-2.5">
                    {p.steps.map((s, i) => (
                      <button
                        key={i}
                        onClick={() => toggleStep(p.id, i)}
                        className="flex items-start gap-2.5 p-2.5 rounded-xl text-left transition-colors"
                        style={{ background: s.done ? C.greenSoft : C.gray100 }}
                      >
                        <div className="w-5 h-5 rounded-full flex items-center justify-center flex-shrink-0 mt-0.5" style={{ background: s.done ? C.green : "white", border: s.done ? "none" : `1.5px solid ${C.gray300}` }}>
                          {s.done && <Check size={12} color="white" />}
                        </div>
                        <div>
                          <div className="text-xs font-medium" style={{ color: C.ink }}>{s.label}</div>
                          <div className="text-[11px]" style={{ color: C.gray500 }}>{s.responsavel}{s.data ? ` · ${s.data}` : ""}</div>
                        </div>
                      </button>
                    ))}
                  </div>
                )}
              </Card>
            );
          })}
        </div>
      )}
    </div>
  );
}

/* ============================================================
   MAPA CORPORAL
   ============================================================ */
function BodyMap({ affected }) {
  const dotStyle = (region) => ({
    fill: affected.includes(region) ? C.orange : C.gray300,
    transition: "fill 0.3s",
  });
  return (
    <svg viewBox="0 0 120 220" className="w-full max-w-[140px] mx-auto">
      <circle cx="60" cy="22" r="16" fill={C.gray100} stroke={C.gray300} />
      <circle cx="60" cy="18" r="6" style={dotStyle("mental")} />
      <rect x="42" y="40" width="36" height="55" rx="10" fill={C.gray100} stroke={C.gray300} />
      <circle cx="60" cy="55" r="6" style={dotStyle("respiratorio")} />
      <circle cx="60" cy="75" r="6" style={dotStyle("abdomen")} />
      <rect x="30" y="45" width="10" height="45" rx="5" fill={C.gray100} stroke={C.gray300} />
      <circle cx="35" cy="70" r="5" style={dotStyle("braco")} />
      <rect x="80" y="45" width="10" height="45" rx="5" fill={C.gray100} stroke={C.gray300} />
      <circle cx="85" cy="52" r="5" style={dotStyle("ombro")} />
      <rect x="48" y="95" width="10" height="70" rx="5" fill={C.gray100} stroke={C.gray300} />
      <rect x="62" y="95" width="10" height="70" rx="5" fill={C.gray100} stroke={C.gray300} />
      <circle cx="53" cy="130" r="6" style={dotStyle("coluna")} />
      <circle cx="53" cy="160" r="5" style={dotStyle("tornozelo")} />
    </svg>
  );
}

/* ============================================================
   FICHA DO COLABORADOR
   ============================================================ */
function Ficha({ atestados, retornos, asos, colaboradores }) {
  const [selectedId, setSelectedId] = useState("");
  const empById = makeEmpById(colaboradores);

  useEffect(() => {
    if (colaboradores.length > 0 && !colaboradores.some((c) => c.matricula === selectedId)) {
      setSelectedId(colaboradores[0].matricula);
    }
    if (colaboradores.length === 0 && selectedId) setSelectedId("");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [colaboradores]);

  if (colaboradores.length === 0) {
    return (
      <div className="max-w-7xl mx-auto px-6 py-8">
        <SectionTitle eyebrow="Saúde Ocupacional" title="Ficha do Colaborador" />
        <Card className="p-5">
          <EmptyState icon={UserRound} title="Nenhum colaborador cadastrado" subtitle="Importe a planilha de colaboradores na aba Importação de Dados para começar a consultar fichas." />
        </Card>
      </div>
    );
  }

  const e = empById(selectedId);
  const history = atestados.filter((a) => a.colaboradorId === selectedId);
  const retornosColab = retornos.filter((r) => r.colaboradorId === selectedId);
  const asoColab = asos.find((a) => a.colaboradorId === selectedId);
  const affected = [...new Set(history.map((a) => BODY_REGIONS[a.cid]).filter(Boolean))];

  const timeline = [
    ...history.flatMap((a) => [
      { date: a.inicio, label: `Atestado iniciado — ${CID_LABELS[a.cid]}` },
      { date: a.fim, label: `Fim do afastamento (${a.dias} dias)` },
    ]),
    ...retornosColab.map((r) => ({
      date: r.dataPrevista,
      label: r.concluido ? "Retorno concluído" : "Retorno programado",
    })),
  ].sort((a, b) => new Date(b.date) - new Date(a.date));

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle eyebrow="Saúde Ocupacional" title="Ficha do Colaborador" />
      <div className="flex items-center gap-2 mb-6">
        <Search size={16} color={C.gray500} />
        <select className={inputCls} style={inputStyle} value={selectedId} onChange={(ev) => setSelectedId(ev.target.value)}>
          {colaboradores.map((emp) => <option key={emp.matricula} value={emp.matricula}>{emp.nome} — matrícula {emp.matricula}</option>)}
        </select>
      </div>

      <div className="grid lg:grid-cols-3 gap-5">
        <Card className="p-6 lg:col-span-1">
          <div className="flex flex-col items-center text-center mb-5">
            <div className="w-16 h-16 rounded-full flex items-center justify-center text-lg font-bold text-white mb-3" style={{ background: C.orange }}>
              {e.nome.split(" ").map((n) => n[0]).slice(0, 2).join("")}
            </div>
            <div className="font-semibold" style={{ color: C.ink }}>{e.nome}</div>
            <div className="text-xs" style={{ color: C.gray500 }}>{e.funcao || "—"}</div>
          </div>
          <div className="flex flex-col gap-2 text-sm mb-6">
            <div className="flex justify-between"><span style={{ color: C.gray500 }}>Matrícula</span><span style={{ color: C.ink }}>{e.matricula}</span></div>
            <div className="flex justify-between"><span style={{ color: C.gray500 }}>Setor</span><span style={{ color: C.ink }}>{e.setor}</span></div>
            <div className="flex justify-between"><span style={{ color: C.gray500 }}>Gestor</span><span style={{ color: C.ink }}>{e.gestor || "—"}</span></div>
            <div className="flex justify-between"><span style={{ color: C.gray500 }}>Telefone</span><span style={{ color: C.ink }}>{e.telefone || "—"}</span></div>
            <div className="flex justify-between"><span style={{ color: C.gray500 }}>E-mail</span><span style={{ color: C.ink, fontSize: 12 }}>{e.email || "—"}</span></div>
            {asoColab && (
              <div className="flex justify-between items-center pt-1">
                <span style={{ color: C.gray500 }}>ASO</span>
                <Pill tone={asoColab.status === "Em dia" ? "green" : asoColab.status === "Próximo do vencimento" ? "amber" : asoColab.status === "Vencido" ? "red" : "gray"}>{asoColab.status}</Pill>
              </div>
            )}
          </div>
          <div className="text-xs font-semibold uppercase tracking-wide mb-3" style={{ color: C.gray500 }}>Mapa corporal</div>
          <BodyMap affected={affected} />
          <div className="text-[11px] text-center mt-2" style={{ color: C.gray500 }}>Regiões destacadas conforme CIDs registrados</div>
        </Card>

        <div className="lg:col-span-2 flex flex-col gap-5">
          <Card className="p-5">
            <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>Histórico de atestados e afastamentos</div>
            {history.length === 0 ? (
              <EmptyState title="Nenhum registro encontrado" subtitle="Atestados cadastrados para este colaborador aparecerão aqui." />
            ) : (
              <table className="w-full text-sm">
                <thead>
                  <tr className="text-left" style={{ color: C.gray500 }}>
                    {["Período", "Dias", "CID", "Status", "Anexo"].map((h) => <th key={h} className="pb-2 text-xs uppercase font-medium">{h}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {history.map((a) => (
                    <tr key={a.id} className="border-t" style={{ borderColor: C.gray100 }}>
                      <td className="py-2.5" style={{ color: C.gray700 }}>{a.inicio} – {a.fim}</td>
                      <td className="py-2.5" style={{ color: C.ink }}>{a.dias}</td>
                      <td className="py-2.5" style={{ color: C.gray700 }}>{a.cid}</td>
                      <td className="py-2.5"><Pill tone={a.status === "Encaminhado" ? "orange" : "gray"}>{a.status}</Pill></td>
                      <td className="py-2.5"><Paperclip size={14} color={C.gray500} /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </Card>

          <Card className="p-5">
            <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>Linha do tempo</div>
            {timeline.length === 0 ? (
              <div className="text-sm" style={{ color: C.gray500 }}>Sem eventos registrados.</div>
            ) : (
              <div className="flex flex-col gap-4">
                {timeline.map((t, i) => (
                  <div key={i} className="flex gap-3">
                    <div className="flex flex-col items-center">
                      <div className="w-2.5 h-2.5 rounded-full" style={{ background: C.orange }} />
                      {i !== timeline.length - 1 && <div className="w-px flex-1" style={{ background: C.gray300 }} />}
                    </div>
                    <div className="pb-1">
                      <div className="text-xs font-medium" style={{ color: C.ink }}>{t.label}</div>
                      <div className="text-[11px]" style={{ color: C.gray500 }}>{t.date}</div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </Card>
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   RELATÓRIOS
   ============================================================ */
function Relatorios({ atestados, colaboradores }) {
  const reportTypes = ["Atestados", "Afastamentos", "Absenteísmo", "Retornos", "ASOs", "CIDs", "Ranking por gestor", "Ranking por setor"];
  const [selected, setSelected] = useState("Atestados");
  const empById = makeEmpById(colaboradores);
  const setoresList = [...new Set(colaboradores.map((c) => c.setor).filter(Boolean))].sort();
  const gestoresList = [...new Set(colaboradores.map((c) => c.gestor).filter(Boolean))].sort();

  const exportCsv = () => {
    const rows = [["Matrícula", "Colaborador", "Setor", "Gestor", "CID", "Dias", "Status"]];
    atestados.forEach((a) => {
      const e = empById(a.colaboradorId);
      rows.push([e.matricula, e.nome, e.setor, e.gestor || "", a.cid, a.dias, a.status]);
    });
    const csv = rows.map((r) => r.join(";")).join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `relatorio-${selected.toLowerCase().replace(/ /g, "-")}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle eyebrow="Saúde Ocupacional" title="Relatórios" />
      <Card className="p-6 mb-6">
        <div className="grid md:grid-cols-4 gap-4 mb-5">
          <Field label="Tipo de relatório">
            <select className={inputCls} style={inputStyle} value={selected} onChange={(e) => setSelected(e.target.value)}>
              {reportTypes.map((r) => <option key={r}>{r}</option>)}
            </select>
          </Field>
          <Field label="Período"><input type="month" className={inputCls} style={inputStyle} defaultValue="2026-07" /></Field>
          <Field label="Setor">
            <select className={inputCls} style={inputStyle}><option>Todos</option>{setoresList.map((s) => <option key={s}>{s}</option>)}</select>
          </Field>
          <Field label="Gestor">
            <select className={inputCls} style={inputStyle}><option>Todos</option>{gestoresList.map((g) => <option key={g}>{g}</option>)}</select>
          </Field>
        </div>
        <div className="flex gap-2">
          <PrimaryButton disabled={atestados.length === 0} onClick={exportCsv}><Download size={16} /> Exportar Excel (CSV)</PrimaryButton>
          <GhostButton onClick={() => window.print()}><FileText size={16} /> Exportar PDF</GhostButton>
        </div>
      </Card>

      <Card className="p-5">
        <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>Pré-visualização — {selected}</div>
        {atestados.length === 0 ? (
          <EmptyState icon={BarChart3} title="Nenhum dado para exibir" subtitle="Cadastre atestados para gerar relatórios." />
        ) : (
          <table className="w-full text-sm">
            <thead>
              <tr className="text-left" style={{ color: C.gray500 }}>
                {["Colaborador", "Setor", "Gestor", "CID", "Dias", "Status"].map((h) => <th key={h} className="pb-2 text-xs uppercase font-medium">{h}</th>)}
              </tr>
            </thead>
            <tbody>
              {atestados.map((a) => {
                const e = empById(a.colaboradorId);
                return (
                  <tr key={a.id} className="border-t" style={{ borderColor: C.gray100 }}>
                    <td className="py-2.5" style={{ color: C.ink }}>{e.nome}</td>
                    <td className="py-2.5" style={{ color: C.gray700 }}>{e.setor}</td>
                    <td className="py-2.5" style={{ color: C.gray700 }}>{e.gestor || "—"}</td>
                    <td className="py-2.5" style={{ color: C.gray700 }}>{a.cid}</td>
                    <td className="py-2.5" style={{ color: C.ink }}>{a.dias}</td>
                    <td className="py-2.5"><Pill tone={a.status === "Encaminhado" ? "orange" : "gray"}>{a.status}</Pill></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </Card>
    </div>
  );
}

/* ============================================================
   CONFIGURAÇÕES
   ============================================================ */
function Configuracoes({ role, setRole, setPage }) {
  const [users, setUsers] = useState([]);
  const [form, setForm] = useState({ nome: "", email: "", cargo: "", setor: "", gestor: "", senha: "", confirmar: "" });
  const [showForm, setShowForm] = useState(false);
  const [showPw, setShowPw] = useState(false);

  const submit = (e) => {
    e.preventDefault();
    if (!form.nome || !form.email || form.senha !== form.confirmar) return;
    setUsers((prev) => [...prev, { ...form, ativo: true }]);
    setForm({ nome: "", email: "", cargo: "", setor: "", gestor: "", senha: "", confirmar: "" });
    setShowForm(false);
  };

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle eyebrow="Administração" title="Configurações" action={<PrimaryButton onClick={() => setShowForm((v) => !v)}><Plus size={16} /> Novo usuário</PrimaryButton>} />

      <Card className="p-5 mb-6">
        <div className="text-sm font-semibold mb-3" style={{ color: C.ink }}>Perfil de acesso (demonstração)</div>
        <div className="flex gap-2">
          {["Administrador", "Usuário"].map((r) => (
            <button key={r} onClick={() => setRole(r)} className="px-4 py-2 rounded-xl text-sm font-semibold"
              style={{ background: role === r ? C.orange : C.gray100, color: role === r ? "white" : C.gray700 }}>
              {r}
            </button>
          ))}
        </div>
        <div className="text-xs mt-2" style={{ color: C.gray500 }}>Alternar para "Usuário" oculta os itens Importação de Dados e Configurações do menu superior.</div>
      </Card>

      <Card className="p-5 mb-6 flex items-center justify-between gap-3 flex-wrap" style={{ background: C.orangeSoft, border: "none" }}>
        <div className="flex items-center gap-3">
          <Upload size={18} color={C.orangeDark} />
          <span className="text-sm font-medium" style={{ color: C.orangeDark }}>
            Para cadastrar colaboradores em lote (matrícula, nome, função e setor), use a Importação de Dados.
          </span>
        </div>
        <GhostButton onClick={() => setPage("importacao")}>Ir para Importação de Dados</GhostButton>
      </Card>

      {showForm && (
        <Card className="p-6 mb-6">
          <form onSubmit={submit} className="grid md:grid-cols-3 gap-4">
            <Field label="Nome"><input className={inputCls} style={inputStyle} value={form.nome} onChange={(e) => setForm({ ...form, nome: e.target.value })} /></Field>
            <Field label="E-mail"><input type="email" className={inputCls} style={inputStyle} value={form.email} onChange={(e) => setForm({ ...form, email: e.target.value })} /></Field>
            <Field label="Cargo"><input className={inputCls} style={inputStyle} value={form.cargo} onChange={(e) => setForm({ ...form, cargo: e.target.value })} /></Field>
            <Field label="Setor"><input className={inputCls} style={inputStyle} value={form.setor} onChange={(e) => setForm({ ...form, setor: e.target.value })} /></Field>
            <Field label="Gestor (opcional)"><input className={inputCls} style={inputStyle} value={form.gestor} onChange={(e) => setForm({ ...form, gestor: e.target.value })} /></Field>
            <Field label="Senha">
              <div className="relative">
                <input type={showPw ? "text" : "password"} className={inputCls + " w-full pr-9"} style={inputStyle} value={form.senha} onChange={(e) => setForm({ ...form, senha: e.target.value })} />
                <button type="button" onClick={() => setShowPw((v) => !v)} className="absolute right-2.5 top-2.5">{showPw ? <EyeOff size={15} color={C.gray500} /> : <Eye size={15} color={C.gray500} />}</button>
              </div>
            </Field>
            <Field label="Confirmar senha"><input type={showPw ? "text" : "password"} className={inputCls} style={inputStyle} value={form.confirmar} onChange={(e) => setForm({ ...form, confirmar: e.target.value })} /></Field>
            <div className="md:col-span-3 flex gap-2 justify-end">
              <GhostButton type="button" onClick={() => setShowForm(false)}>Cancelar</GhostButton>
              <PrimaryButton type="submit">Salvar usuário</PrimaryButton>
            </div>
          </form>
        </Card>
      )}

      <Card className="p-5">
        <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>Usuários cadastrados</div>
        {users.length === 0 ? (
          <EmptyState icon={Users} title="Nenhum usuário cadastrado" subtitle="Usuários criados aqui terão acesso ao sistema conforme o perfil definido." />
        ) : (
          <table className="w-full text-sm">
            <thead>
              <tr className="text-left" style={{ color: C.gray500 }}>
                {["Nome", "E-mail", "Cargo", "Setor", "Status", ""].map((h) => <th key={h} className="pb-2 text-xs uppercase font-medium">{h}</th>)}
              </tr>
            </thead>
            <tbody>
              {users.map((u, i) => (
                <tr key={i} className="border-t" style={{ borderColor: C.gray100 }}>
                  <td className="py-2.5 font-medium" style={{ color: C.ink }}>{u.nome}</td>
                  <td className="py-2.5" style={{ color: C.gray700 }}>{u.email}</td>
                  <td className="py-2.5" style={{ color: C.gray700 }}>{u.cargo}</td>
                  <td className="py-2.5" style={{ color: C.gray700 }}>{u.setor}</td>
                  <td className="py-2.5"><Pill tone={u.ativo ? "green" : "gray"}>{u.ativo ? "Ativo" : "Inativo"}</Pill></td>
                  <td className="py-2.5">
                    <button
                      onClick={() => setUsers((prev) => prev.map((x, idx) => idx === i ? { ...x, ativo: !x.ativo } : x))}
                      className="text-xs font-semibold"
                      style={{ color: C.orange }}
                    >
                      {u.ativo ? "Desativar" : "Ativar"}
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </Card>
    </div>
  );
}

/* ============================================================
   IMPORTAÇÃO DE DADOS (somente Administrador)
   Migração inicial / cargas em lote da base de colaboradores.
   Colunas esperadas: matrícula, nome, função, setor.
   Matrícula é a chave única: se já existir, o cadastro é
   atualizado; caso contrário, um novo colaborador é criado.
   ============================================================ */
const HEADER_ALIASES = {
  matricula: "matricula",
  matriculafuncional: "matricula",
  registro: "matricula",
  nome: "nome",
  nomecompleto: "nome",
  funcao: "funcao",
  cargo: "funcao",
  setor: "setor",
  departamento: "setor",
  area: "setor",
};

function normalizeHeader(h) {
  return String(h)
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z]/g, "");
}

function ImportacaoDados({ colaboradores, importColaboradores, addColaboradorManual }) {
  const fileInputRef = useRef(null);
  const [fileName, setFileName] = useState("");
  const [rawRows, setRawRows] = useState(null);
  const [error, setError] = useState("");
  const [result, setResult] = useState(null);
  const [loading, setLoading] = useState(false);

  const emptyManualForm = { matricula: "", nome: "", funcao: "", setor: "", gestor: "", telefone: "", email: "", genero: "" };
  const [showManualForm, setShowManualForm] = useState(false);
  const [manualForm, setManualForm] = useState(emptyManualForm);
  const [pendingDuplicate, setPendingDuplicate] = useState(null);
  const [manualMsg, setManualMsg] = useState(null);

  function submitManual(e) {
    e.preventDefault();
    const data = {
      matricula: manualForm.matricula.trim(),
      nome: manualForm.nome.trim(),
      funcao: manualForm.funcao.trim(),
      setor: manualForm.setor.trim(),
      gestor: manualForm.gestor.trim(),
      telefone: manualForm.telefone.trim(),
      email: manualForm.email.trim(),
      genero: manualForm.genero,
    };
    if (!data.matricula || !data.nome || !data.funcao || !data.setor) return;

    const existing = colaboradores.find((c) => c.matricula === data.matricula);
    if (existing) {
      setPendingDuplicate(data);
      return;
    }
    applyManual(data);
  }

  function applyManual(data) {
    const existiaAntes = colaboradores.some((c) => c.matricula === data.matricula);
    addColaboradorManual(data);
    setManualMsg(
      existiaAntes
        ? `Cadastro de ${data.nome} (matrícula ${data.matricula}) atualizado com sucesso.`
        : `${data.nome} cadastrado com sucesso. Já disponível em Atestados, Retornos, ASOs, Ficha e Relatórios.`
    );
    setTimeout(() => setManualMsg(null), 5000);
    setManualForm(emptyManualForm);
    setPendingDuplicate(null);
    setShowManualForm(false);
  }

  function mapHeaders(headerKeys) {
    const mapping = {};
    headerKeys.forEach((h) => {
      const norm = normalizeHeader(h);
      if (HEADER_ALIASES[norm]) mapping[h] = HEADER_ALIASES[norm];
    });
    return mapping;
  }

  async function handleFile(ev) {
    const file = ev.target.files[0];
    if (!file) return;
    setError("");
    setResult(null);
    setRawRows(null);
    setFileName(file.name);
    setLoading(true);
    const ext = file.name.split(".").pop().toLowerCase();

    try {
      let dataRows = [];
      if (ext === "csv") {
        const text = await file.text();
        const parsed = Papa.parse(text, { header: true, skipEmptyLines: true });
        dataRows = parsed.data;
      } else if (ext === "xlsx" || ext === "xls") {
        const buffer = await file.arrayBuffer();
        const wb = XLSX.read(buffer, { type: "array" });
        const firstSheet = wb.Sheets[wb.SheetNames[0]];
        dataRows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
      } else {
        setError("Formato não suportado. Envie um arquivo .csv, .xlsx ou .xls.");
        setLoading(false);
        return;
      }

      if (!dataRows.length) {
        setError("A planilha está vazia.");
        setLoading(false);
        return;
      }

      const headerKeys = Object.keys(dataRows[0]);
      const mapping = mapHeaders(headerKeys);
      const mappedFields = Object.values(mapping);
      if (!mappedFields.includes("matricula") || !mappedFields.includes("nome")) {
        setError("Não foi possível identificar as colunas obrigatórias (matrícula e nome). Verifique o cabeçalho da planilha — colunas esperadas: matrícula, nome, função, setor.");
        setLoading(false);
        return;
      }

      const normalizedRows = dataRows.map((row, idx) => {
        const out = { matricula: "", nome: "", funcao: "", setor: "" };
        Object.entries(mapping).forEach(([origKey, field]) => {
          out[field] = String(row[origKey] ?? "").trim();
        });
        return { ...out, _linha: idx + 2 };
      });

      setRawRows(normalizedRows);
    } catch (err) {
      setError("Não foi possível ler o arquivo. Verifique o formato e tente novamente.");
    } finally {
      setLoading(false);
    }
  }

  const preview = useMemo(() => {
    if (!rawRows) return null;
    const seen = new Map();
    const invalidas = [];
    let duplicadasNaPlanilha = 0;

    rawRows.forEach((r) => {
      if (!r.matricula || !r.nome) {
        invalidas.push(r);
        return;
      }
      if (seen.has(r.matricula)) duplicadasNaPlanilha++;
      seen.set(r.matricula, r);
    });

    const validRows = Array.from(seen.values());
    const existingSet = new Set(colaboradores.map((c) => c.matricula));
    const novos = validRows.filter((r) => !existingSet.has(r.matricula)).length;
    const atualizados = validRows.length - novos;

    return { validRows, invalidas, duplicadasNaPlanilha, novos, atualizados, totalLidas: rawRows.length };
  }, [rawRows, colaboradores]);

  function confirmImport() {
    if (!preview || preview.validRows.length === 0) return;
    const r = importColaboradores(preview.validRows);
    setResult({ ...r, total: preview.validRows.length });
    setRawRows(null);
    setFileName("");
    if (fileInputRef.current) fileInputRef.current.value = "";
  }

  function cancelPreview() {
    setRawRows(null);
    setFileName("");
    setError("");
    if (fileInputRef.current) fileInputRef.current.value = "";
  }

  return (
    <div className="max-w-7xl mx-auto px-6 py-8">
      <SectionTitle eyebrow="Administração" title="Importação de Dados" />

      <Card className="p-6 mb-6">
        <div className="flex items-center justify-between gap-3 mb-1 flex-wrap">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-lg flex items-center justify-center flex-shrink-0" style={{ background: C.orangeSoft }}>
              <UserRound size={18} color={C.orange} />
            </div>
            <div>
              <div className="text-sm font-semibold" style={{ color: C.ink }}>Cadastro manual</div>
              <div className="text-xs" style={{ color: C.gray500 }}>Para casos avulsos, sem precisar de uma planilha.</div>
            </div>
          </div>
          <GhostButton onClick={() => setShowManualForm((v) => !v)}>
            <Plus size={16} /> {showManualForm ? "Fechar" : "Cadastrar colaborador"}
          </GhostButton>
        </div>

        {manualMsg && (
          <div className="flex items-center gap-2.5 p-3 rounded-xl mt-4" style={{ background: C.greenSoft }}>
            <Check size={16} color={C.green} />
            <span className="text-sm font-medium" style={{ color: C.green }}>{manualMsg}</span>
          </div>
        )}

        {pendingDuplicate && (
          <div className="p-4 rounded-xl mt-4" style={{ background: C.amberSoft }}>
            <div className="flex items-start gap-2.5">
              <AlertTriangle size={16} color={C.amber} style={{ marginTop: 2 }} />
              <div className="text-sm font-medium" style={{ color: C.amber }}>
                Já existe um colaborador com a matrícula {pendingDuplicate.matricula}
                ({colaboradores.find((c) => c.matricula === pendingDuplicate.matricula)?.nome}).
                Deseja atualizar esse cadastro com os novos dados informados?
              </div>
            </div>
            <div className="flex gap-2 justify-end mt-3">
              <GhostButton onClick={() => setPendingDuplicate(null)}>Cancelar</GhostButton>
              <PrimaryButton onClick={() => applyManual(pendingDuplicate)}>Atualizar cadastro</PrimaryButton>
            </div>
          </div>
        )}

        {showManualForm && (
          <form onSubmit={submitManual} className="grid md:grid-cols-3 gap-4 mt-5">
            <Field label="Matrícula">
              <input className={inputCls} style={inputStyle} value={manualForm.matricula} onChange={(e) => setManualForm({ ...manualForm, matricula: e.target.value })} required />
            </Field>
            <Field label="Nome">
              <input className={inputCls} style={inputStyle} value={manualForm.nome} onChange={(e) => setManualForm({ ...manualForm, nome: e.target.value })} required />
            </Field>
            <Field label="Função">
              <input className={inputCls} style={inputStyle} value={manualForm.funcao} onChange={(e) => setManualForm({ ...manualForm, funcao: e.target.value })} required />
            </Field>
            <Field label="Setor">
              <input className={inputCls} style={inputStyle} value={manualForm.setor} onChange={(e) => setManualForm({ ...manualForm, setor: e.target.value })} required />
            </Field>
            <Field label="Gestor (opcional)">
              <input className={inputCls} style={inputStyle} value={manualForm.gestor} onChange={(e) => setManualForm({ ...manualForm, gestor: e.target.value })} />
            </Field>
            <Field label="Gênero (opcional)">
              <select className={inputCls} style={inputStyle} value={manualForm.genero} onChange={(e) => setManualForm({ ...manualForm, genero: e.target.value })}>
                <option value="">Não informado</option>
                <option value="M">Masculino</option>
                <option value="F">Feminino</option>
              </select>
            </Field>
            <Field label="Telefone (opcional)">
              <input className={inputCls} style={inputStyle} value={manualForm.telefone} onChange={(e) => setManualForm({ ...manualForm, telefone: e.target.value })} />
            </Field>
            <Field label="E-mail (opcional)">
              <input type="email" className={inputCls} style={inputStyle} value={manualForm.email} onChange={(e) => setManualForm({ ...manualForm, email: e.target.value })} />
            </Field>
            <div className="md:col-span-3 flex gap-2 justify-end">
              <GhostButton type="button" onClick={() => { setShowManualForm(false); setManualForm(emptyManualForm); }}>Cancelar</GhostButton>
              <PrimaryButton type="submit">Salvar colaborador</PrimaryButton>
            </div>
          </form>
        )}
      </Card>

      <Card className="p-6 mb-6">
        <div className="flex items-start gap-3 mb-5">
          <div className="w-10 h-10 rounded-lg flex items-center justify-center flex-shrink-0" style={{ background: C.orangeSoft }}>
            <FileUp size={18} color={C.orange} />
          </div>
          <div>
            <div className="text-sm font-semibold mb-1" style={{ color: C.ink }}>Importação em lote (Excel/CSV)</div>
            <div className="text-xs" style={{ color: C.gray500 }}>
              Envie um arquivo .csv, .xlsx ou .xls com as colunas <b>matrícula, nome, função e setor</b>. A matrícula é a chave única:
              se já existir no sistema, o cadastro é atualizado; caso contrário, um novo colaborador é criado. Depois da importação,
              o colaborador já aparece disponível para seleção em Atestados, Retornos, ASOs, Ficha e Relatórios — sem precisar
              redigitar nada. Use a planilha apenas para a carga inicial ou lotes grandes; o uso diário é feito direto no sistema.
            </div>
          </div>
        </div>

        <div className="flex items-center gap-3 flex-wrap">
          <label
            className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold text-white cursor-pointer transition-all hover:brightness-105"
            style={{ background: C.orange }}
          >
            <Upload size={16} /> Selecionar planilha
            <input ref={fileInputRef} type="file" accept=".csv,.xlsx,.xls" className="hidden" onChange={handleFile} />
          </label>
          {fileName && <span className="text-sm" style={{ color: C.gray700 }}>{fileName}</span>}
          {loading && <span className="text-sm" style={{ color: C.gray500 }}>Lendo arquivo...</span>}
        </div>

        {error && (
          <div className="flex items-center gap-2.5 p-3 rounded-xl mt-4" style={{ background: C.redSoft }}>
            <AlertTriangle size={16} color={C.red} />
            <span className="text-sm font-medium" style={{ color: C.red }}>{error}</span>
          </div>
        )}

        {result && (
          <div className="flex items-center gap-2.5 p-3 rounded-xl mt-4" style={{ background: C.greenSoft }}>
            <Check size={16} color={C.green} />
            <span className="text-sm font-medium" style={{ color: C.green }}>
              Importação concluída: {result.novos} novo(s) colaborador(es) criado(s) e {result.atualizados} atualizado(s).
              Dashboard, ASOs, Ficha do Colaborador e formulários já estão prontos para uso.
            </span>
          </div>
        )}
      </Card>

      {preview && (
        <Card className="p-6 mb-6">
          <div className="text-sm font-semibold mb-4" style={{ color: C.ink }}>Resumo antes de confirmar</div>
          <div className="grid grid-cols-2 md:grid-cols-4 gap-3 mb-5">
            <div className="p-3 rounded-xl text-center" style={{ background: C.gray100 }}>
              <div className="text-lg font-bold" style={{ color: C.ink }}>{preview.totalLidas}</div>
              <div className="text-[11px]" style={{ color: C.gray500 }}>Linhas lidas</div>
            </div>
            <div className="p-3 rounded-xl text-center" style={{ background: C.greenSoft }}>
              <div className="text-lg font-bold" style={{ color: C.green }}>{preview.novos}</div>
              <div className="text-[11px]" style={{ color: C.green }}>Novos cadastros</div>
            </div>
            <div className="p-3 rounded-xl text-center" style={{ background: C.orangeSoft }}>
              <div className="text-lg font-bold" style={{ color: C.orangeDark }}>{preview.atualizados}</div>
              <div className="text-[11px]" style={{ color: C.orangeDark }}>Atualizações (matrícula já existente)</div>
            </div>
            <div className="p-3 rounded-xl text-center" style={{ background: preview.invalidas.length || preview.duplicadasNaPlanilha ? C.redSoft : C.gray100 }}>
              <div className="text-lg font-bold" style={{ color: preview.invalidas.length || preview.duplicadasNaPlanilha ? C.red : C.ink }}>
                {preview.invalidas.length + preview.duplicadasNaPlanilha}
              </div>
              <div className="text-[11px]" style={{ color: preview.invalidas.length || preview.duplicadasNaPlanilha ? C.red : C.gray500 }}>Erros / duplicidades</div>
            </div>
          </div>

          {preview.invalidas.length > 0 && (
            <div className="text-xs mb-3" style={{ color: C.red }}>
              {preview.invalidas.length} linha(s) ignorada(s) por falta de matrícula ou nome (ex.: linha {preview.invalidas[0]._linha}).
            </div>
          )}
          {preview.duplicadasNaPlanilha > 0 && (
            <div className="text-xs mb-3" style={{ color: C.orangeDark }}>
              {preview.duplicadasNaPlanilha} matrícula(s) repetida(s) dentro da própria planilha — mantida a última ocorrência de cada uma.
            </div>
          )}

          <div className="text-xs font-semibold uppercase tracking-wide mb-2" style={{ color: C.gray500 }}>Pré-visualização</div>
          <div className="max-h-72 overflow-auto rounded-xl" style={{ border: `1px solid ${C.gray300}` }}>
            <table className="w-full text-sm">
              <thead className="sticky top-0 bg-white">
                <tr className="text-left" style={{ color: C.gray500 }}>
                  {["Matrícula", "Nome", "Função", "Setor", "Situação"].map((h) => (
                    <th key={h} className="pb-2 pt-2 px-3 font-medium text-xs uppercase tracking-wide">{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {preview.validRows.map((r) => {
                  const existente = colaboradores.some((c) => c.matricula === r.matricula);
                  return (
                    <tr key={r.matricula} className="border-t" style={{ borderColor: C.gray100 }}>
                      <td className="py-2 px-3" style={{ color: C.ink }}>{r.matricula}</td>
                      <td className="py-2 px-3 font-medium" style={{ color: C.ink }}>{r.nome}</td>
                      <td className="py-2 px-3" style={{ color: C.gray700 }}>{r.funcao || "—"}</td>
                      <td className="py-2 px-3" style={{ color: C.gray700 }}>{r.setor || "—"}</td>
                      <td className="py-2 px-3">{existente ? <Pill tone="orange">Atualização</Pill> : <Pill tone="green">Novo</Pill>}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="flex gap-2 justify-end mt-5">
            <GhostButton onClick={cancelPreview}>Cancelar</GhostButton>
            <PrimaryButton onClick={confirmImport} disabled={preview.validRows.length === 0}>
              <Check size={16} /> Confirmar importação
            </PrimaryButton>
          </div>
        </Card>
      )}

      <Card className="p-5">
        <div className="text-sm font-semibold mb-3" style={{ color: C.ink }}>Colaboradores atualmente cadastrados ({colaboradores.length})</div>
        {colaboradores.length === 0 ? (
          <EmptyState icon={Users} title="Nenhum colaborador cadastrado ainda" subtitle="Importe uma planilha acima para começar." />
        ) : (
          <div className="max-h-80 overflow-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="text-left" style={{ color: C.gray500 }}>
                  {["Matrícula", "Nome", "Função", "Setor"].map((h) => <th key={h} className="pb-2 font-medium text-xs uppercase tracking-wide">{h}</th>)}
                </tr>
              </thead>
              <tbody>
                {colaboradores.map((c) => (
                  <tr key={c.matricula} className="border-t" style={{ borderColor: C.gray100 }}>
                    <td className="py-2" style={{ color: C.ink }}>{c.matricula}</td>
                    <td className="py-2 font-medium" style={{ color: C.ink }}>{c.nome}</td>
                    <td className="py-2" style={{ color: C.gray700 }}>{c.funcao || "—"}</td>
                    <td className="py-2" style={{ color: C.gray700 }}>{c.setor || "—"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </Card>
    </div>
  );
}

/* ============================================================
   ROOT APP
   ============================================================ */
export default function App() {
  const [authed, setAuthed] = useState(false);
  const [showLoading, setShowLoading] = useState(false);
  const [page, setPage] = useState("dashboard");
  const [role, setRole] = useState("Administrador");

  /* ==========================================================
     PERSISTÊNCIA — os dados do sistema são salvos no armazenamento
     próprio dos artifacts do Claude (window.storage), como um banco
     chave-valor compartilhado entre quem usa este artifact. Veja o
     comentário completo próximo ao useEffect de salvamento abaixo.
     ========================================================== */
  const STORAGE_KEY = "porthealth:database";
  const [hydrated, setHydrated] = useState(false);
  const [syncStatus, setSyncStatus] = useState("saving"); // "saving" | "saved" | "error"
  const saveTimer = useRef(null);

  /* ==========================================================
     BASE DE DADOS ÚNICA E COMPARTILHADA — sistema em branco.
     Colaboradores entram via Importação de Dados (ou, no dia a
     dia, ao serem selecionados nos formulários já existentes).
     Todo módulo lê e escreve neste mesmo estado, então qualquer
     alteração aparece em tempo real em todo o sistema.
     ========================================================== */
  const [colaboradores, setColaboradores] = useState(INITIAL_COLABORADORES);
  const [atestados, setAtestados] = useState(INITIAL_ATESTADOS);
  const [retornos, setRetornos] = useState(INITIAL_RETORNOS);
  const [asos, setAsos] = useState(INITIAL_ASOS);
  const [processos, setProcessos] = useState(INITIAL_PROCESSOS);

  const idCounters = useRef({ atestado: 0, retorno: 0, processo: 0 });

  // Carrega os dados salvos assim que o artifact abre.
  useEffect(() => {
    let cancelled = false;
    async function load() {
      try {
        const res = await window.storage.get(STORAGE_KEY, true);
        if (!cancelled && res && res.value) {
          const data = JSON.parse(res.value);
          setColaboradores(data.colaboradores || []);
          setAtestados(data.atestados || []);
          setRetornos(data.retornos || []);
          setAsos(data.asos || []);
          setProcessos(data.processos || []);
          if (data.idCounters) idCounters.current = data.idCounters;
        }
      } catch (err) {
        // Sem dado salvo ainda (primeiro uso) — segue com o sistema em branco.
      } finally {
        if (!cancelled) {
          setHydrated(true);
          setSyncStatus("saved");
        }
      }
    }
    load();
    return () => { cancelled = true; };
  }, []);

  async function persist() {
    try {
      setSyncStatus("saving");
      const payload = JSON.stringify({ colaboradores, atestados, retornos, asos, processos, idCounters: idCounters.current });
      const res = await window.storage.set(STORAGE_KEY, payload, true);
      setSyncStatus(res ? "saved" : "error");
    } catch (err) {
      setSyncStatus("error");
    }
  }

  // Salva automaticamente (com um pequeno atraso) sempre que os
  // dados mudam — cadastro, edição ou exclusão em qualquer módulo.
  useEffect(() => {
    if (!hydrated) return; // evita sobrescrever o salvo antes do carregamento inicial
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(persist, 350);
    return () => clearTimeout(saveTimer.current);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [colaboradores, atestados, retornos, asos, processos, hydrated]);

  // Importar planilha de colaboradores: matrícula como chave única.
  // Atualiza cadastros existentes, cria os novos e já provisiona
  // um registro de ASO em branco para cada colaborador novo.
  // Cadastro manual de um único colaborador. Se a matrícula já
  // existir, o cadastro é atualizado (o chamador deve confirmar
  // a duplicidade antes de invocar esta função); caso contrário,
  // um novo colaborador é criado e já ganha um registro de ASO.
  function addColaboradorManual(data) {
    const existing = colaboradores.find((c) => c.matricula === data.matricula);
    setColaboradores((prev) => {
      const map = new Map(prev.map((c) => [c.matricula, c]));
      map.set(data.matricula, existing
        ? { ...existing, nome: data.nome, funcao: data.funcao, setor: data.setor, gestor: data.gestor || "", telefone: data.telefone || "", email: data.email || "", genero: data.genero || "" }
        : { matricula: data.matricula, nome: data.nome, funcao: data.funcao, setor: data.setor, gestor: data.gestor || "", telefone: data.telefone || "", email: data.email || "", genero: data.genero || "" });
      return Array.from(map.values());
    });

    if (!existing) {
      setAsos((prev) => {
        if (prev.some((a) => a.colaboradorId === data.matricula)) return prev;
        return [...prev, { colaboradorId: data.matricula, ultimoASO: "", proximoASO: "", diasRestantes: null, status: "Sem registro" }];
      });
    }

    return { novo: !existing };
  }

  function importColaboradores(rows) {
    const existingMatriculas = new Set(colaboradores.map((c) => c.matricula));
    const novos = rows.filter((r) => !existingMatriculas.has(r.matricula)).length;
    const atualizados = rows.length - novos;

    setColaboradores((prev) => {
      const map = new Map(prev.map((c) => [c.matricula, c]));
      rows.forEach((r) => {
        const existing = map.get(r.matricula);
        map.set(r.matricula, existing
          ? { ...existing, nome: r.nome, funcao: r.funcao, setor: r.setor }
          : { matricula: r.matricula, nome: r.nome, funcao: r.funcao, setor: r.setor, gestor: "", telefone: "", email: "", genero: "" });
      });
      return Array.from(map.values());
    });

    setAsos((prev) => {
      const existingAsoIds = new Set(prev.map((a) => a.colaboradorId));
      const novosAsos = rows
        .filter((r) => !existingAsoIds.has(r.matricula))
        .map((r) => ({ colaboradorId: r.matricula, ultimoASO: "", proximoASO: "", diasRestantes: null, status: "Sem registro" }));
      return [...prev, ...novosAsos];
    });

    return { novos, atualizados };
  }

  // Cadastrar atestado -> cria automaticamente o Checklist de Processo
  // e, quando aplicável, a Agenda de Retorno — sem ação manual extra.
  function addAtestado(formData) {
    const dias = Math.max(diffDays(formData.inicio, formData.fim), 0);
    const regraAutomatica = dias > 13 || SAUDE_MENTAL_CIDS.includes(formData.cid);

    idCounters.current.atestado += 1;
    const atestadoId = idCounters.current.atestado;
    const novoAtestado = {
      id: atestadoId,
      colaboradorId: formData.colaboradorId,
      inicio: formData.inicio,
      fim: formData.fim,
      cid: formData.cid,
      status: formData.status,
      dias,
      regraAutomatica,
    };
    setAtestados((prev) => [novoAtestado, ...prev]);

    idCounters.current.processo += 1;
    const hoje = "2026-07-12";
    const novoProcesso = {
      id: idCounters.current.processo,
      atestadoId,
      steps: STEP_TEMPLATE.map((label, i) => ({
        label,
        responsavel: i % 2 === 0 ? "Saúde Ocupacional" : "RH",
        data: i === 0 ? hoje : "",
        done: i === 0,
      })),
    };
    setProcessos((prev) => [novoProcesso, ...prev]);

    const retornoCriado = dias >= 2;
    if (retornoCriado) {
      idCounters.current.retorno += 1;
      const fimDate = new Date(formData.fim + "T00:00:00");
      fimDate.setDate(fimDate.getDate() + 1);
      const novoRetorno = {
        id: idCounters.current.retorno,
        colaboradorId: formData.colaboradorId,
        dataPrevista: fimDate.toISOString().slice(0, 10),
        consultaAgendada: false,
        dataConsulta: "",
        compareceu: false,
        concluido: false,
      };
      setRetornos((prev) => [novoRetorno, ...prev]);
    }

    return { retornoCriado };
  }

  function addRetorno(formData) {
    idCounters.current.retorno += 1;
    const novo = {
      id: idCounters.current.retorno,
      colaboradorId: formData.colaboradorId,
      dataPrevista: formData.dataPrevista,
      consultaAgendada: !!formData.dataConsulta,
      dataConsulta: formData.dataConsulta || "",
      compareceu: false,
      concluido: false,
    };
    setRetornos((prev) => [novo, ...prev]);
  }

  // Concluir/alterar um retorno reflete de imediato no Dashboard,
  // na Ficha do Colaborador e nos Relatórios (mesmo array de estado).
  function updateRetorno(id, patch) {
    setRetornos((prev) => prev.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  }

  // Registrar/renovar ASO recalcula status e dias restantes, e
  // atualiza indicadores, visão por gestor e alertas de vencimento.
  function renewAso(colaboradorId) {
    setAsos((prev) =>
      prev.map((a) => {
        if (a.colaboradorId !== colaboradorId) return a;
        const hoje = new Date("2026-07-12T00:00:00");
        const prox = new Date("2026-07-12T00:00:00");
        prox.setDate(prox.getDate() + 365);
        return {
          ...a,
          ultimoASO: hoje.toISOString().slice(0, 10),
          proximoASO: prox.toISOString().slice(0, 10),
          diasRestantes: 365,
          status: computeAsoStatus(365),
        };
      })
    );
  }

  function toggleProcessoStep(processoId, stepIndex) {
    setProcessos((prev) =>
      prev.map((p) => {
        if (p.id !== processoId) return p;
        const steps = p.steps.map((s, i) =>
          i === stepIndex ? { ...s, done: !s.done, data: !s.done ? "2026-07-12" : "" } : s
        );
        return { ...p, steps };
      })
    );
  }

  let content;

  if (!authed && !showLoading) {
    content = <LoginScreen onLogin={() => setShowLoading(true)} />;
  } else if (!authed && showLoading) {
    content = <LoadingScreen onDone={() => { setAuthed(true); setShowLoading(false); }} />;
  } else {
    const isAdmin = role === "Administrador";
    const effectivePage = (!isAdmin && (page === "config" || page === "importacao")) ? "dashboard" : page;

    const pages = {
      dashboard: <Dashboard atestados={atestados} retornos={retornos} asos={asos} processos={processos} colaboradores={colaboradores} />,
      atestados: <Atestados atestados={atestados} addAtestado={addAtestado} colaboradores={colaboradores} />,
      retornos: <Retornos retornos={retornos} addRetorno={addRetorno} updateRetorno={updateRetorno} colaboradores={colaboradores} />,
      asos: <AsosPage asos={asos} renewAso={renewAso} colaboradores={colaboradores} />,
      checklist: <Checklist processos={processos} atestados={atestados} toggleStep={toggleProcessoStep} colaboradores={colaboradores} />,
      ficha: <Ficha atestados={atestados} retornos={retornos} asos={asos} colaboradores={colaboradores} />,
      relatorios: <Relatorios atestados={atestados} colaboradores={colaboradores} />,
      importacao: <ImportacaoDados colaboradores={colaboradores} importColaboradores={importColaboradores} addColaboradorManual={addColaboradorManual} />,
      config: <Configuracoes role={role} setRole={setRole} setPage={setPage} />,
    };

    content = (
      <div className="min-h-screen w-full flex flex-col" style={{ background: C.gray100, fontFamily: FONT_STACK }}>
        <TopNav
          page={page}
          setPage={setPage}
          role={role}
          onLogout={() => setAuthed(false)}
          atestados={atestados}
          retornos={retornos}
          asos={asos}
          processos={processos}
          colaboradores={colaboradores}
          syncStatus={syncStatus}
          onRetrySync={persist}
        />
        <div className="flex-1">{pages[effectivePage]}</div>
        <Footer />
      </div>
    );
  }

  return (
    <>
      <style>{`@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap');`}</style>
      {content}
    </>
  );
}
