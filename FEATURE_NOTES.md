### Information for particular features of WinDevLib

### Direct3D 8 / D3DX8 on 64bit

WinDevLib supports these on 64bit platforms in the following ways:

For Direct3D 8, a custom fork of https://github.com/crosire/d3d8to9, found at https://github.com/fafalone/d3d8to9, that transparently replaces D3D8 with a translation layer to D3D9.

For D3DX8 and d3dxof.dll, WinDevLib provides a full re-implementation. You can call any function as you typically would.


...more documentation coming soon
