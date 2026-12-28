function [x_star,k]=iterate1(phi,x0,ep,Nmax)
% 不动点迭代法：求方程 x=phi(x) 的不动点（即 f(x)=0 的根）
% 输入：phi - 迭代函数(inline/函数句柄)，x0 - 初始近似值，
%       ep - 精度(默认1e-5)，Nmax - 最大迭代次数(默认500)
% 输出：x_star - 近似根，k - 实际迭代次数
if nargin<4, Nmax=500; end
if nargin<3, ep=1e-5; end
if ep<=0, error('iterate1: ep 必须为正数'); end
x=x0; old_x=x+2*ep; k=0;
while abs(old_x-x)>ep && k<Nmax
    old_x=x;
    x=phi(old_x);
    k=k+1;
end
x_star=x;
converged = abs(old_x-x) <= ep;
if ~converged
    warning('iterate1: 达到最大迭代次数，可能未收敛');
end
end
