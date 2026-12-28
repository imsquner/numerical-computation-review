% run_all.m : 数值计算大作业 8 个实验的算例（题目 -> 命令 -> 答案）
% 输出真实数值结果，作为报告 answer 的依据
fprintf('================ 实验一 不动点迭代法 ================\n');
% 例2.4 (老师例题)
phi=inline('exp(-x)');
[x_star,k]=iterate1(phi,0.5);
fprintf('例2.4  x=exp(-x), x0=0.5        : x_star=%.10f, k=%d\n', x_star, k);
% 作业 1(5)
phi=inline('2^(-x)');
[x_star,k]=iterate1(phi,0.5);
fprintf('作业1(5) x=2^(-x), x0=0.5      : x_star=%.10f, k=%d\n', x_star, k);
% 作业 3 三种迭代形式
x0=1.5;
phi1=inline('1+1/x^2');
[x1,k1]=iterate1(phi1,x0);
phi2=inline('(1+x^2)^(1/3)');
[x2,k2]=iterate1(phi2,x0);
phi3=inline('sqrt(1/(x-1))');
[x3,k3]=iterate1(phi3,x0,1e-5,50);
fprintf('作业3  phi1 x=1+1/x^2          : x=%.10f, k=%d\n', x1, k1);
fprintf('作业3  phi2 x=(1+x^2)^(1/3)    : x=%.10f, k=%d\n', x2, k2);
fprintf('作业3  phi3 x=sqrt(1/(x-1))    : x=%.6f%+.6fi, k=%d(未收敛)\n', real(x3), imag(x3), k3);
fprintf('作业3  根(4位有效数字)          : %.4g\n', x2);

fprintf('================ 实验二 Newton-Raphson 切线法 ================\n');
% 作业 4
f=inline('x^3-2*x^2-4*x-7'); df=inline('3*x^2-4*x-4');
[x,k]=newton(f,df,3.5,1e-6);
fprintf('作业4   x^3-2x^2-4x-7=0, x0=3.5 : x=%.12f, k=%d\n', x, k);
% 作业 2(1)
f=inline('4*cos(x)-exp(x)'); df=inline('-4*sin(x)-exp(x)');
[x,k]=newton(f,df,pi/4,1e-6);
fprintf('作业2(1) 4cosx=e^x, x0=pi/4     : x=%.12f, k=%d\n', x, k);
% 作业 14
f=inline('x^2-2*x-exp(x)+2'); df=inline('2*x-2-exp(x)');
[x,k]=newton(f,df,1,1e-9);
fprintf('作业14  x^2-2x-e^x+2=0, x0=1    : x=%.12f, k=%d\n', x, k);

fprintf('================ 实验三 Jacobi 迭代法 ================\n');
% 题 10 (Jacobi 收敛)
A=[1 -2 2; -1 1 -1; -2 -2 1]; b=[-12;0;10];
[x,k]=jacobi(A,b,zeros(3,1),0.0005,500);
fprintf('题10 Jacobi(收敛) : x=[%.6f %.6f %.6f], k=%d\n', x(1),x(2),x(3),k);
% 题 11 (Jacobi 发散)
A=[2 1 1; 1 1 1; 1 1 2]; b=[0;3;1];
[x,k]=jacobi(A,b,zeros(3,1),0.0005,50);
fprintf('题11 Jacobi(发散) : x=[%.6f %.6f %.6f], k=%d(未收敛)\n', x(1),x(2),x(3),k);

fprintf('================ 实验四 Gauss-Seidel 迭代法 ================\n');
% 题 11 (GS 收敛)
A=[2 1 1; 1 1 1; 1 1 2]; b=[0;3;1];
[x,k]=gauss_seidel(A,b,zeros(3,1),0.0005,500);
fprintf('题11 GS(收敛) : x=[%.6f %.6f %.6f], k=%d\n', x(1),x(2),x(3),k);
% 题 10 (GS 发散)
A=[1 -2 2; -1 1 -1; -2 -2 1]; b=[-12;0;10];
[x,k]=gauss_seidel(A,b,zeros(3,1),0.0005,50);
fprintf('题10 GS(发散) : x=[%.6f %.6f %.6f], k=%d(未收敛)\n', x(1),x(2),x(3),k);

fprintf('================ 实验五 Lagrange 插值 ================\n');
x=[100 121]; y=[10 11];
fprintf('例5.1 线性(2节点)  f(115)    = %.6f\n', lagrange(x,y,115));
x=[100 121 144]; y=[10 11 12];
fprintf('例5.1 抛物线(3节点) f(115)   = %.6f\n', lagrange(x,y,115));
x=[0.32 0.34 0.36]; y=[0.314567 0.333487 0.352274];
fprintf('例5.3 抛物线       f(0.3367) = %.6f\n', lagrange(x,y,0.3367));
x=[-0.1 0.3 0.7 1.1]; y=[0.995 0.955 0.765 0.454];
fprintf('作业2 三次插值 f(0.2)=%.6f, f(0.8)=%.6f\n', lagrange(x,y,0.2), lagrange(x,y,0.8));

fprintf('================ 实验六 Newton 插值 ================\n');
x=[0 1 2 3 4]; y=[0 16 46 88 0];
n=length(x); A=zeros(n); A(:,1)=y(:);
for j=2:n, for i=j:n, A(i,j)=(A(i,j-1)-A(i-1,j-1))/(x(i)-x(i-j+1)); end, end
fprintf('作业4 差商表对角线(各阶差商): ');
fprintf('%.4f ', diag(A)); fprintf('\n');
fprintf('作业4 Newton插值 f(2.5) = %.6f\n', newton_interp(x,y,2.5));
x=[0.125 0.25 0.375 0.5 0.625 0.75];
y=[0.79618 0.77334 0.74371 0.70414 0.65632 0.60228];
fprintf('作业5 三次Newton插值 f(0.1581) = %.6f\n', newton_interp(x(1:4),y(1:4),0.1581));
fprintf('作业5 三次Newton插值 f(0.636)  = %.6f\n', newton_interp(x(3:6),y(3:6),0.636));

fprintf('================ 实验七 复合梯形公式 ================\n');
x=-1:0.1:1; y=exp(-x.^2);
fprintf('例7.3 tquad(exp(-x^2),[-1,1],n=20) = %.6f\n', tquad(x,y));
x=linspace(0,1,9); y=x./(4+x.^2);
fprintf('作业7.1(1) tquad(x/(4+x^2),[0,1],n=8) = %.8f\n', tquad(x,y));
x=linspace(0,1,9); y=1./(1+x.^3);
fprintf('作业7.2(1) tquad(1/(1+x^3),[0,1],n=8) = %.8f\n', tquad(x,y));

fprintf('================ 实验八 复合 Simpson 公式 ================\n');
x=-1:0.1:1; y=exp(-x.^2);
fprintf('例7.4 squad(exp(-x^2),[-1,1],n=20) = %.6f\n', squad(x,y));
x=0:0.125:1; y=sin(x)./x; y(1)=1;
fprintf('例7.5 squad(sin(x)/x,[0,1],n=8) = %.8f\n', squad(x,y));
x=linspace(0,1,9); y=x./(4+x.^2);
fprintf('作业7.1(1) squad(x/(4+x^2),[0,1],n=8) = %.8f\n', squad(x,y));
x=linspace(0,1,9); y=1./(1+x.^3);
fprintf('作业7.2(1) squad(1/(1+x^3),[0,1],n=8) = %.8f\n', squad(x,y));

fprintf('================ ALL DONE ================\n');
