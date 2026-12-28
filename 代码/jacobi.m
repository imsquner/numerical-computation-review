function [x,k]=jacobi(A,b,x0,ep,Nmax)
% Jacobi 迭代法：求解线性方程组 Ax=b
% 输入：A - 系数矩阵，b - 右端向量，x0 - 初始向量，
%       ep - 精度(默认1e-5)，Nmax - 最大迭代次数(默认500)
% 输出：x - 近似解，k - 实际迭代次数
n=length(b);
if nargin<5, Nmax=500; end
if nargin<4, ep=1e-5; end
if nargin<3, x0=zeros(n,1); end
if ep<=0, error('jacobi: ep 必须为正数'); end
x=x0(:); k=0; converged=false;
D=diag(diag(A));
L=-tril(A,-1); U=-triu(A,1);
B=D\(L+U); g=D\b;
while k<Nmax
    x1=B*x+g;
    k=k+1;
    if norm(x1-x,inf)<=ep
        x=x1; converged=true; break;
    end
    x=x1;
end
if ~converged
    warning('jacobi: 达到最大迭代次数，可能未收敛');
end
end
