function [x,k]=newton(f,df,x0,ep,Nmax)
% Newton-Raphson 切线法：求方程 f(x)=0 的根
% 输入：f - 函数(inline)，df - 导数(inline)，x0 - 初始近似值，
%       ep - 精度(默认1e-5)，Nmax - 最大迭代次数(默认500)
% 输出：x - 近似根，k - 实际迭代次数
if nargin<5, Nmax=500; end
if nargin<4, ep=1e-5; end
if ep<=0, error('newton: ep 必须为正数'); end
x=x0; k=0; converged=false;
while k<Nmax
    x1=x-f(x)/df(x);
    k=k+1;
    if abs(x1-x)<=ep
        x=x1; converged=true; break;
    end
    x=x1;
end
if ~converged
    warning('newton: 达到最大迭代次数，可能未收敛');
end
end
